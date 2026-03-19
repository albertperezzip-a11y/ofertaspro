"""
OfertasPRO - Backend FastAPI v1.3 (Google Sheets storage)
Cada tabla es una pestaña dentro de un Google Spreadsheet.
"""
import os, json, uuid, io, csv, time
from datetime import datetime, timedelta
from pathlib import Path
from typing import Optional, List
from fastapi import FastAPI, HTTPException, UploadFile, File
from fastapi.staticfiles import StaticFiles
from fastapi.responses import FileResponse, StreamingResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
import gspread
from google.oauth2.service_account import Credentials

BASE_DIR = Path(__file__).resolve().parent.parent
STATIC_DIR = BASE_DIR / "static"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
_creds_json = os.environ.get("GOOGLE_CREDENTIALS", "")
SPREADSHEET_ID = os.environ.get("SPREADSHEET_ID", "")

PRECIOS_COLUMNS = ["id","fecha_registro","fecha_oferta","articulo_id","articulo_desc","origen","cosecha","logistica","proveedor_id","proveedor_nombre","precio_compra","moneda_compra","icoterm","gastos","moneda_gastos","total","observaciones"]
AUDIT_COLUMNS = ["id","ts","user","action","detail"]
MASTER_TABS = ["articulos","proveedores","origenes","monedas","icoterms","logisticas"]

# --- Google Sheets client ---
_gs_client = None
_spreadsheet = None

def get_client():
    global _gs_client
    if _gs_client is None:
        if not _creds_json:
            raise RuntimeError("GOOGLE_CREDENTIALS no configurada")
        creds = Credentials.from_service_account_info(json.loads(_creds_json), scopes=SCOPES)
        _gs_client = gspread.authorize(creds)
    return _gs_client

def get_spreadsheet():
    global _spreadsheet
    if _spreadsheet is None:
        if not SPREADSHEET_ID:
            raise RuntimeError("SPREADSHEET_ID no configurada")
        _spreadsheet = get_client().open_by_key(SPREADSHEET_ID)
    return _spreadsheet

def get_ws(tab):
    ss = get_spreadsheet()
    try:
        return ss.worksheet(tab)
    except gspread.exceptions.WorksheetNotFound:
        ws = ss.add_worksheet(title=tab, rows=1000, cols=20)
        if tab == "precios": ws.append_row(PRECIOS_COLUMNS)
        elif tab == "audit": ws.append_row(AUDIT_COLUMNS)
        return ws

# --- Cache ---
_cache = {}
_cache_ts = {}
CACHE_TTL = 15

def read_sheet(tab, force=False):
    now = time.time()
    if not force and tab in _cache and (now - _cache_ts.get(tab, 0)) < CACHE_TTL:
        return _cache[tab]
    try:
        data = get_ws(tab).get_all_records()
        result = [{k: str(v) if v is not None else "" for k, v in row.items()} for row in data]
        _cache[tab] = result
        _cache_ts[tab] = now
        return result
    except Exception as e:
        print(f"[ERROR] {tab}: {e}")
        return _cache.get(tab, [])

def write_sheet(tab, data, columns=None):
    ws = get_ws(tab)
    ws.clear()
    if not data:
        if columns: ws.append_row(columns)
        _cache[tab] = []
        _cache_ts[tab] = time.time()
        return
    cols = columns or list(data[0].keys())
    rows = [cols] + [[str(row.get(c, "")) for c in cols] for row in data]
    ws.update(range_name=f"A1:{gspread.utils.rowcol_to_a1(len(rows), len(cols)).split('!')[0] if False else chr(64 + min(len(cols), 26))}{len(rows)}", values=rows)
    _cache[tab] = data
    _cache_ts[tab] = time.time()

def append_rows_gs(tab, rows_data, columns):
    ws = get_ws(tab)
    vals = [[str(row.get(c, "")) for c in columns] for row in rows_data]
    ws.append_rows(vals)
    _cache.pop(tab, None)

def invalidate(tab=None):
    if tab:
        _cache.pop(tab, None)
        _cache_ts.pop(tab, None)
    else:
        _cache.clear()
        _cache_ts.clear()

# --- Helpers ---
def pn(v):
    if v is None or v == "": return 0.0
    try: return float(str(v).strip().replace(" ", "").replace(",", "."))
    except: return 0.0

def add_audit(action, detail, user="Admin"):
    e = {"id": str(uuid.uuid4())[:12], "ts": datetime.now().isoformat(), "user": user, "action": action, "detail": detail}
    try: append_rows_gs("audit", [e], AUDIT_COLUMNS)
    except Exception as ex: print(f"[AUDIT ERROR] {ex}")

def detect_sep(line):
    sc, cc, tc = line.count(";"), line.count(","), line.count("\t")
    return ";" if sc >= cc and sc >= tc else ("," if cc >= tc else "\t")

def parse_csv_text(text):
    lines = [l for l in text.replace("\r\n", "\n").replace("\r", "\n").split("\n") if l.strip()]
    if not lines: return []
    sep = detect_sep(lines[0])
    return [dict(r) for r in csv.DictReader(io.StringIO(text), delimiter=sep)]

# --- App ---
app = FastAPI(title="OfertasPRO", version="1.3.0")
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"])
if STATIC_DIR.exists():
    app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

class PrecioIn(BaseModel):
    fecha_oferta: str; articulo_id: str; articulo_desc: str = ""; origen: str = ""; cosecha: str = ""
    logistica: str = ""; proveedor_id: str; proveedor_nombre: str = ""; precio_compra: str = "0"
    moneda_compra: str = "€"; icoterm: str = ""; gastos: str = "0"; moneda_gastos: str = "€"; observaciones: str = ""

class PrecioUpdate(BaseModel):
    fecha_oferta: Optional[str] = None; articulo_id: Optional[str] = None; articulo_desc: Optional[str] = None
    origen: Optional[str] = None; cosecha: Optional[str] = None; logistica: Optional[str] = None
    proveedor_id: Optional[str] = None; proveedor_nombre: Optional[str] = None; precio_compra: Optional[str] = None
    moneda_compra: Optional[str] = None; icoterm: Optional[str] = None; gastos: Optional[str] = None
    moneda_gastos: Optional[str] = None; observaciones: Optional[str] = None

@app.get("/")
def serve_index():
    idx = STATIC_DIR / "index.html"
    return FileResponse(str(idx)) if idx.exists() else {"message": "OfertasPRO API activa"}

@app.get("/api/health")
def health():
    try:
        ss = get_spreadsheet()
        return {"ok": True, "spreadsheet": ss.title, "tabs": [ws.title for ws in ss.worksheets()]}
    except Exception as e:
        return {"ok": False, "error": str(e)}

# --- MAESTROS ---
@app.get("/api/maestros/{tabla}")
def get_maestro(tabla: str):
    if tabla not in MASTER_TABS: raise HTTPException(404)
    d = read_sheet(tabla)
    return {"tabla": tabla, "count": len(d), "data": d}

@app.post("/api/maestros/{tabla}/import")
async def import_maestro(tabla: str, file: UploadFile = File(...)):
    if tabla not in MASTER_TABS: raise HTTPException(404)
    text = (await file.read()).decode("utf-8-sig")
    new_rows = parse_csv_text(text)
    if not new_rows: raise HTTPException(400, "Sin datos")
    existing = read_sheet(tabla, force=True)
    fc = list(new_rows[0].keys())[0]
    em = {r.get(fc, ""): r for r in existing}
    added = updated = 0
    for row in new_rows:
        row = {k: str(v) if v is not None else "" for k, v in row.items()}
        k = row.get(fc, "")
        if not k: continue
        if k in em: em[k].update(row); updated += 1
        else: em[k] = row; added += 1
    write_sheet(tabla, list(em.values()), list(new_rows[0].keys()))
    add_audit(f"Import {tabla}", f"+{added}, ~{updated}")
    return {"tabla": tabla, "added": added, "updated": updated, "total": len(em)}

@app.delete("/api/maestros/{tabla}")
def clear_maestro(tabla: str):
    if tabla not in MASTER_TABS: raise HTTPException(404)
    write_sheet(tabla, [], None)
    add_audit(f"Borrado {tabla}", "Todo eliminado")
    return {"ok": True}

@app.get("/api/maestros/{tabla}/export")
def export_maestro(tabla: str):
    if tabla not in MASTER_TABS: raise HTTPException(404)
    data = read_sheet(tabla)
    if not data: raise HTTPException(404, "Sin datos")
    cols = list(data[0].keys())
    o = io.StringIO()
    w = csv.DictWriter(o, fieldnames=cols, delimiter=";", extrasaction="ignore"); w.writeheader(); w.writerows(data)
    return StreamingResponse(io.BytesIO(o.getvalue().encode("utf-8-sig")), media_type="text/csv",
                             headers={"Content-Disposition": f"attachment; filename={tabla}_export.csv"})

# --- PRECIOS ---
@app.get("/api/precios")
def get_precios(proveedor: str = "", articulo: str = "", fecha_desde: str = "", fecha_hasta: str = "",
                texto: str = "", origen: str = "", sort_by: str = "fecha_oferta", sort_dir: str = "desc",
                page: int = 0, per_page: int = 50):
    d = read_sheet("precios")
    if proveedor: pl = proveedor.lower(); d = [r for r in d if pl in (r.get("proveedor_nombre", "") + r.get("proveedor_id", "")).lower()]
    if articulo: al = articulo.lower(); d = [r for r in d if al in (r.get("articulo_desc", "") + r.get("articulo_id", "")).lower()]
    if origen: ol = origen.lower(); d = [r for r in d if ol in r.get("origen", "").lower()]
    if fecha_desde: d = [r for r in d if r.get("fecha_oferta", "") >= fecha_desde]
    if fecha_hasta: d = [r for r in d if r.get("fecha_oferta", "") <= fecha_hasta]
    if texto: t = texto.lower(); d = [r for r in d if t in json.dumps(r, ensure_ascii=False).lower()]
    rev = sort_dir == "desc"
    if sort_by in {"precio_compra", "gastos", "total"}: d.sort(key=lambda r: pn(r.get(sort_by, 0)), reverse=rev)
    else: d.sort(key=lambda r: r.get(sort_by, ""), reverse=rev)
    tc = len(d)
    return {"total": tc, "page": page, "per_page": per_page, "data": d[page * per_page:(page + 1) * per_page]}

@app.post("/api/precios")
def create_precio(p: PrecioIn):
    t = pn(p.precio_compra) + pn(p.gastos)
    rec = {"id": str(uuid.uuid4())[:12], "fecha_registro": datetime.now().isoformat(),
           "fecha_oferta": p.fecha_oferta, "articulo_id": p.articulo_id, "articulo_desc": p.articulo_desc,
           "origen": p.origen, "cosecha": p.cosecha, "logistica": p.logistica,
           "proveedor_id": p.proveedor_id, "proveedor_nombre": p.proveedor_nombre,
           "precio_compra": p.precio_compra, "moneda_compra": p.moneda_compra,
           "icoterm": p.icoterm, "gastos": p.gastos, "moneda_gastos": p.moneda_gastos,
           "total": str(round(t, 4)), "observaciones": p.observaciones}
    append_rows_gs("precios", [rec], PRECIOS_COLUMNS)
    add_audit("Precio registrado", f"Art:{rec['articulo_id']} Prov:{rec['proveedor_id']}")
    return rec

@app.put("/api/precios/{pid}")
def update_precio(pid: str, u: PrecioUpdate):
    d = read_sheet("precios", force=True); found = False
    for r in d:
        if r.get("id") == pid:
            for k, v in u.dict(exclude_none=True).items(): r[k] = v
            r["total"] = str(round(pn(r.get("precio_compra", 0)) + pn(r.get("gastos", 0)), 4)); found = True; break
    if not found: raise HTTPException(404)
    write_sheet("precios", d, PRECIOS_COLUMNS)
    add_audit("Precio editado", f"ID:{pid}")
    return {"ok": True}

@app.delete("/api/precios/{pid}")
def delete_precio(pid: str):
    d = read_sheet("precios", force=True); nd = [r for r in d if r.get("id") != pid]
    if len(nd) == len(d): raise HTTPException(404)
    write_sheet("precios", nd, PRECIOS_COLUMNS)
    add_audit("Precio eliminado", f"ID:{pid}")
    return {"ok": True}

@app.post("/api/precios/import")
async def import_precios(file: UploadFile = File(...)):
    text = (await file.read()).decode("utf-8-sig"); rows = parse_csv_text(text)
    if not rows: raise HTTPException(400, "Sin datos")
    mapped = []
    for r in rows:
        t = pn(r.get("precio_compra", r.get("Precio", r.get("precio", 0)))) + pn(r.get("gastos", r.get("Gastos", 0)))
        mapped.append({"id": str(uuid.uuid4())[:12], "fecha_registro": datetime.now().isoformat(),
            "fecha_oferta": r.get("fecha_oferta", r.get("Fecha", datetime.now().strftime("%Y-%m-%d"))),
            "articulo_id": r.get("articulo_id", r.get("Código", r.get("codigo", ""))),
            "articulo_desc": r.get("articulo_desc", r.get("Descripción", r.get("descripcion", ""))),
            "origen": r.get("origen", r.get("Origen", "")),
            "cosecha": r.get("cosecha", r.get("Cosecha", "")),
            "logistica": r.get("logistica", r.get("Logistica", "")),
            "proveedor_id": r.get("proveedor_id", r.get("Cód. proveedor", r.get("cod_proveedor", ""))),
            "proveedor_nombre": r.get("proveedor_nombre", r.get("Proveedor", r.get("proveedor", ""))),
            "precio_compra": str(r.get("precio_compra", r.get("Precio", r.get("precio", "0")))),
            "moneda_compra": r.get("moneda_compra", r.get("Moneda", "€")),
            "icoterm": r.get("icoterm", r.get("Icoterm", "")),
            "gastos": str(r.get("gastos", r.get("Gastos", "0"))),
            "moneda_gastos": r.get("moneda_gastos", "€"),
            "total": str(round(t, 4)),
            "observaciones": r.get("observaciones", r.get("Observaciones", ""))})
    append_rows_gs("precios", mapped, PRECIOS_COLUMNS)
    add_audit("Import precios", f"{len(mapped)} reg.")
    invalidate("precios")
    return {"imported": len(mapped), "total": len(read_sheet("precios", force=True))}

@app.get("/api/precios/export")
def export_precios(proveedor: str = "", articulo: str = "", fecha_desde: str = "", fecha_hasta: str = "", origen: str = ""):
    d = read_sheet("precios")
    if proveedor: d = [r for r in d if proveedor.lower() in r.get("proveedor_nombre", "").lower()]
    if articulo: d = [r for r in d if articulo.lower() in (r.get("articulo_desc", "") + r.get("articulo_id", "")).lower()]
    if origen: d = [r for r in d if origen.lower() in r.get("origen", "").lower()]
    if fecha_desde: d = [r for r in d if r.get("fecha_oferta", "") >= fecha_desde]
    if fecha_hasta: d = [r for r in d if r.get("fecha_oferta", "") <= fecha_hasta]
    o = io.StringIO(); w = csv.DictWriter(o, fieldnames=PRECIOS_COLUMNS, delimiter=";", extrasaction="ignore"); w.writeheader(); w.writerows(d)
    return StreamingResponse(io.BytesIO(o.getvalue().encode("utf-8-sig")), media_type="text/csv",
                             headers={"Content-Disposition": "attachment; filename=precios_export.csv"})

# --- ANÁLISIS ---
def _filt(data, art_id, origen=""):
    r = [x for x in data if x.get("articulo_id") == art_id]
    if origen: r = [x for x in r if x.get("origen", "").lower() == origen.lower()]
    return r

def _origs(data, art_id):
    return sorted(set(r["origen"] for r in data if r.get("articulo_id") == art_id and r.get("origen")))

@app.get("/api/analisis/comparativa/{art_id}")
def get_comparativa(art_id: str, origen: str = ""):
    data = read_sheet("precios"); rel = _filt(data, art_id, origen)
    if not rel: return {"articulo_id": art_id, "origen": origen, "proveedores": [], "origenes_disponibles": _origs(data, art_id)}
    bp = {}
    for r in rel:
        k = r.get("proveedor_id") or r.get("proveedor_nombre")
        if k not in bp: bp[k] = {"nombre": r.get("proveedor_nombre", k), "items": []}
        bp[k]["items"].append(r)
    result = []
    for pd in bp.values():
        tots = [pn(p.get("total", 0)) for p in pd["items"]]
        sp = sorted(pd["items"], key=lambda x: x.get("fecha_oferta", ""), reverse=True); last = sp[0]
        avg = sum(tots) / len(tots); mn, mx = min(tots), max(tots)
        sd = (sum((v - avg) ** 2 for v in tots) / len(tots)) ** 0.5; stab = (1 - sd / avg) * 100 if avg > 0 else 50
        os2 = sorted(set(p.get("origen", "") for p in pd["items"] if p.get("origen")))
        result.append({"nombre": pd["nombre"], "last_price": pn(last.get("total")), "last_date": last.get("fecha_oferta"),
                        "last_origen": last.get("origen", ""), "avg": round(avg, 4), "min": round(mn, 4), "max": round(mx, 4),
                        "stddev": round(sd, 4), "stability": round(stab, 1), "count": len(tots), "origenes": os2})
    best = min(r["last_price"] for r in result) if result else 0
    for r in result: r["diff_pct"] = round((r["last_price"] - best) / best * 100, 2) if best > 0 else 0; r["is_best"] = r["last_price"] == best
    result.sort(key=lambda x: x["last_price"])
    return {"articulo_id": art_id, "origen": origen, "proveedores": result, "origenes_disponibles": _origs(data, art_id)}

@app.get("/api/analisis/evolucion/{art_id}")
def get_evolucion(art_id: str, origen: str = ""):
    data = read_sheet("precios"); rel = _filt(data, art_id, origen)
    bd = {}; ps = set()
    for r in rel:
        d2 = r.get("fecha_oferta", ""); prov = r.get("proveedor_nombre") or r.get("proveedor_id", "")
        if not d2: continue
        ps.add(prov)
        if d2 not in bd: bd[d2] = {"fecha": d2}
        bd[d2][prov] = pn(r.get("total", 0))
    return {"articulo_id": art_id, "origen": origen, "proveedores": list(ps),
            "series": sorted(bd.values(), key=lambda x: x["fecha"]), "origenes_disponibles": _origs(data, art_id)}

@app.get("/api/analisis/decision/{art_id}")
def get_decision(art_id: str, origen: str = ""):
    data = read_sheet("precios"); rel = _filt(data, art_id, origen)
    if not rel: return {"articulo_id": art_id, "origen": origen, "scores": [], "global_avg": 0, "origenes_disponibles": _origs(data, art_id)}
    ga = sum(pn(r.get("total", 0)) for r in rel) / len(rel)
    bp = {}
    for r in rel:
        k = r.get("proveedor_nombre") or r.get("proveedor_id")
        if k not in bp: bp[k] = []
        bp[k].append(r)
    alp = [pn(sorted(items, key=lambda x: x.get("fecha_oferta", ""), reverse=True)[0].get("total", 0)) for items in bp.values()]
    bestp = min(alp) if alp else 0
    scores = []
    for name, items in bp.items():
        tots = [pn(p.get("total", 0)) for p in items]
        si = sorted(items, key=lambda x: x.get("fecha_oferta", ""), reverse=True); last = si[0]
        lp = pn(last.get("total", 0)); avg = sum(tots) / len(tots); mn, mx = min(tots), max(tots)
        sd = (sum((v - avg) ** 2 for v in tots) / len(tots)) ** 0.5; stab = (1 - sd / avg) * 100 if avg > 0 else 50
        trend = 0
        if len(si) >= 4:
            ln2 = sum(pn(p.get("total", 0)) for p in si[:3]) / 3; fn = sum(pn(p.get("total", 0)) for p in si[-3:]) / 3
            trend = ((ln2 - fn) / fn * 100) if fn > 0 else 0
        now = datetime.now(); d90 = now - timedelta(days=90)
        recent = sum(1 for p in items if p.get("fecha_oferta", "") >= d90.strftime("%Y-%m-%d"))
        dm = ((lp - ga) / ga * 100) if ga > 0 else 0
        ps2 = max(0, 100 - (((lp - bestp) / bestp) * 100) * 10) if bestp > 0 else 50
        ss2 = min(100, stab); ts = min(100, 70 + abs(trend)) if trend <= 0 else max(0, 70 - trend)
        fs = min(100, recent * 25); ds = min(100, 80 + abs(dm)) if dm <= 0 else max(0, 80 - dm * 2)
        total_s = (ps2 * 40 + ss2 * 20 + ts * 15 + fs * 10 + ds * 15) / 100
        reasons = []
        if lp == bestp: reasons.append("💰 Mejor precio actual")
        if stab >= 90: reasons.append("🏛️ Alta estabilidad")
        if trend < 0: reasons.append("📉 Tendencia a la baja")
        if dm < 0: reasons.append("📊 Bajo la media del mercado")
        if recent >= 3: reasons.append("🔄 Cotiza frecuentemente")
        os2 = sorted(set(p.get("origen", "") for p in items if p.get("origen")))
        scores.append({"name": name, "last_price": round(lp, 4), "last_date": last.get("fecha_oferta"), "last_origen": last.get("origen", ""),
                        "origenes": os2, "avg": round(avg, 4), "min": round(mn, 4), "max": round(mx, 4),
                        "stability": round(stab, 1), "trend": round(trend, 2), "recent": recent, "dev_market": round(dm, 2),
                        "count": len(items), "price_score": round(ps2), "stability_score": round(ss2),
                        "trend_score": round(ts), "freq_score": round(fs), "dev_score": round(ds), "total_score": round(total_s), "reasons": reasons})
    scores.sort(key=lambda x: x["total_score"], reverse=True)
    if scores: scores[0]["reasons"].insert(0, "🏆 Mayor puntuación global")
    return {"articulo_id": art_id, "origen": origen, "scores": scores, "global_avg": round(ga, 4), "origenes_disponibles": _origs(data, art_id)}

@app.get("/api/analisis/dashboard")
def get_dashboard():
    pr = read_sheet("precios"); total = len(pr)
    pids = set(r.get("proveedor_id") for r in pr); aids = set(r.get("articulo_id") for r in pr)
    d30 = (datetime.now() - timedelta(days=30)).strftime("%Y-%m-%d")
    l30 = sum(1 for r in pr if r.get("fecha_oferta", "") >= d30)
    tots = [pn(r.get("total", 0)) for r in pr]; avg = sum(tots) / len(tots) if tots else 0
    mo = {}
    for r in pr:
        m = r.get("fecha_oferta", "")[:7]
        if not m: continue
        if m not in mo: mo[m] = {"month": m, "total": 0, "count": 0}
        mo[m]["total"] += pn(r.get("total", 0)); mo[m]["count"] += 1
    md = sorted(mo.values(), key=lambda x: x["month"])
    for m in md: m["avg"] = round(m["total"] / m["count"], 4) if m["count"] else 0
    bpr = {}
    for r in pr:
        n = r.get("proveedor_nombre", "")
        if n not in bpr: bpr[n] = {"name": n, "count": 0, "total": 0}
        bpr[n]["count"] += 1; bpr[n]["total"] += pn(r.get("total", 0))
    prk = sorted(bpr.values(), key=lambda x: x["count"], reverse=True)[:8]
    for p in prk: p["avg_price"] = round(p["total"] / p["count"], 4) if p["count"] else 0
    al = [{"id": aid, "desc": next((r.get("articulo_desc", "") for r in pr if r.get("articulo_id") == aid), "")} for aid in aids]
    return {"total_precios": total, "proveedores_activos": len(pids), "articulos_cotizados": len(aids),
            "last_30_days": l30, "avg_price": round(avg, 4), "monthly": md, "prov_ranking": prk,
            "articulos_con_precios": sorted(al, key=lambda x: x["id"])}

@app.get("/api/audit")
def get_audit(search: str = "", limit: int = 200):
    d = read_sheet("audit")
    if search: s = search.lower(); d = [r for r in d if s in json.dumps(r, ensure_ascii=False).lower()]
    return {"count": len(d[:limit]), "data": d[:limit]}

@app.get("/api/audit/export")
def export_audit():
    d = read_sheet("audit")
    if not d: raise HTTPException(404)
    o = io.StringIO(); w = csv.DictWriter(o, fieldnames=AUDIT_COLUMNS, delimiter=";", extrasaction="ignore"); w.writeheader(); w.writerows(d)
    return StreamingResponse(io.BytesIO(o.getvalue().encode("utf-8-sig")), media_type="text/csv",
                             headers={"Content-Disposition": "attachment; filename=audit_export.csv"})
