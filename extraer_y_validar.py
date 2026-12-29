"""
Validador de ventas 'Pendiente de validación' (Contrato inicial - SFUN)
contra la BIBLIA de productos (biblia_productos.xlsx) + parámetros del Plan en SFUN.

Salida: docs/data.js  (consumido por docs/index.html)
"""
import argparse
import datetime
import json
import os
import re
import sys
import time
import unicodedata
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed

import openpyxl
import requests

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(SCRIPT_DIR, "config.json")
BIBLIA_PATH = os.path.join(SCRIPT_DIR, "biblia_productos.xlsx")
DOCS_DIR = os.path.join(SCRIPT_DIR, "docs")
os.makedirs(DOCS_DIR, exist_ok=True)

with open(CONFIG_PATH, encoding="utf-8") as f:
    CFG = json.load(f)
BASE_URL = CFG["sfun_url"].rstrip("/")
INCLUIR_PERSONALES = bool(CFG.get("incluir_datos_personales", False))
TOL = 100  # tolerancia en pesos para diferencias de liquidación

# Políticas (categorías de rechazo)
P_PRODUCTO = "Producto"
P_EXCEDENTES = "Excedentes / Edad"
P_PARENTESCOS = "Parentescos"
P_ESPECIES = "Especies / Mascotas"
P_SERVICIOS = "Servicios adicionales"
P_LIQUIDACION = "Liquidación (precio)"
P_SFUN = "Parámetros SFUN"
P_FIRMA = "Firma del cliente"
POLITICAS = [P_FIRMA, P_PRODUCTO, P_EXCEDENTES, P_PARENTESCOS, P_ESPECIES, P_SERVICIOS, P_LIQUIDACION, P_SFUN]

FIRMA_DIGITAL_OTP = "Firma digital OTP"
FIRMA_DIGITAL_TRAZO = "Firma digital (trazo)"
FIRMA_FISICA = "Firma física con soporte"
FIRMA_FISICA_VERIFICADA = "Firma física verificada"
FIRMA_FISICA_SIN_SOPORTE = "Marcado físico SIN soporte"
FIRMA_POR_VERIFICAR = "Adjunto por verificar (posible firma física)"
FIRMA_ADJ_SIN = "Adjunto SIN firma del cliente"
FIRMA_ADJ_NO_CTO = "Adjunto no es contrato"
SIN_FIRMA = "SIN firma del cliente"
FIRMAS_OK = {FIRMA_DIGITAL_OTP, FIRMA_DIGITAL_TRAZO, FIRMA_FISICA, FIRMA_FISICA_VERIFICADA}
FIRMAS_VERIF_PATH = os.path.join(SCRIPT_DIR, "firmas_verificadas.json")


def full_url(u):
    if not u:
        return ""
    u = str(u)
    if u.startswith("http"):
        return u
    path = u if u.startswith("/") else "/" + u
    return BASE_URL + requests.utils.quote(path, safe="/:?=&%#")


def contrato_url(name):
    return f"{BASE_URL}/app/contrato-inicial/{requests.utils.quote(name)}"


ADJ_LABELS = {
    "copia_de_contrato": "Copia de contrato",
    "soporte_firma_fisica": "Soporte firma física",
    "primer_pago": "Primer pago",
    "segundo_pago": "Segundo pago",
    "autorizacion_libranza": "Autorización libranza",
    "foto_digital": "Foto",
}


def clasificar_firma(ci, files, con_trazo):
    """Clasifica la evidencia de firma del cliente y arma la lista de adjuntos con link."""
    adj = []
    seen = set()
    otp = False
    pdf_firmado = False
    for fl in files:
        url = full_url(fl.get("file_url"))
        if not url or url in seen:
            continue
        seen.add(url)
        fname = str(fl.get("file_name") or "")
        low = fname.lower()
        fld = fl.get("attached_to_field") or ""
        if "firmado_otp" in low:
            otp = True
            tipo = "Contrato firmado (OTP)"
        elif "_firmado" in low:
            pdf_firmado = True
            tipo = "Contrato firmado (PDF)"
        else:
            tipo = ADJ_LABELS.get(fld) or ("Soporte" if fld == "archivo" else "Adjunto")
        adj.append({"t": tipo, "n": fname[:80], "u": url})
    for fld in ("copia_de_contrato", "soporte_firma_fisica"):
        u = full_url(ci.get(fld))
        if u and u not in seen:
            seen.add(u)
            adj.append({"t": ADJ_LABELS[fld], "n": u.rsplit("/", 1)[-1][:80], "u": u})
    tiene_soporte_fisico = bool(ci.get("soporte_firma_fisica") or ci.get("copia_de_contrato"))
    otros_adj = any(a["t"] in ("Adjunto", "Soporte") for a in adj)
    if otp or (ci.get("huella_firma") and pdf_firmado):
        estado = FIRMA_DIGITAL_OTP
    elif con_trazo or pdf_firmado or ci.get("huella_firma"):
        estado = FIRMA_DIGITAL_TRAZO
    elif tiene_soporte_fisico:
        estado = FIRMA_FISICA
    elif int(ci.get("firmado_en_fisico") or 0):
        estado = FIRMA_FISICA_SIN_SOPORTE
    elif otros_adj:
        estado = FIRMA_POR_VERIFICAR
    else:
        estado = SIN_FIRMA
    order = {"Contrato firmado (OTP)": 0, "Contrato firmado (PDF)": 1, "Copia de contrato": 2, "Soporte firma física": 3}
    adj.sort(key=lambda a: order.get(a["t"], 9))
    return estado, adj


# ----------------------------------------------------------------- utilidades
def norm(txt):
    s = unicodedata.normalize("NFKD", str(txt or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().upper()


def norm_key(txt):
    s = norm(txt).lower()
    s = s.replace("smdlv", "smldv")
    s = re.sub(r"[^a-z0-9]", "", s)
    return s


SERV_ALIAS = {
    "postfinales": "postfinalindividual",
    "postfinal": "postfinalindividual",
    "postdestinofinal": "postfinalindividual",
    "cofresuperior": "cofresuperiorind",
    "cofresuperiorprevisionindividual": "cofresuperiorind",
    "ramocubrecajaindividual": "ramocubrecaja",
    "acompanamientomusical": "acompanamientomusicalprevisionindividual",
    "repatriacionamerica": "repatriacionamericayeuropa",
    "expatriacionamericayeuropa": "expatriacionamericayeuropa",
}


def serv_key(txt):
    k = norm_key(txt)
    return SERV_ALIAS.get(k, k)


def is_destino_final(key):
    return key.startswith("destinofinal")


def f2(v, d=0.0):
    try:
        return float(v) if v not in (None, "") else d
    except (TypeError, ValueError):
        return d


def i2(v, d=None):
    try:
        return int(float(v)) if v not in (None, "") else d
    except (TypeError, ValueError):
        return d


def pdate(v):
    try:
        return datetime.date.fromisoformat(str(v)[:10]) if v else None
    except ValueError:
        return None


def age_at(born, ref):
    if not born:
        return None
    return ref.year - born.year - ((ref.month, ref.day) < (born.month, born.day))


def range_match(age, op, rng):
    nums = [int(x) for x in re.findall(r"\d+", str(rng or ""))]
    if age is None or not nums:
        return False
    op = norm(op)
    if op == "MENOR A":
        return age < nums[0]
    if op == "MENOR O IGUAL A":
        return age <= nums[0]
    if op == "MAYOR A":
        return age > nums[0]
    if op == "MAYOR O IGUAL A":
        return age >= nums[0]
    if op == "ENTRE" and len(nums) >= 2:
        return nums[0] <= age <= nums[1]
    if op in ("IGUAL A", "IGUAL"):
        return age == nums[0]
    return False


def tipo_contrato_ok(plan_tc, ci_tc):
    plan_tc, ci_tc = (plan_tc or "").strip(), (ci_tc or "").strip()
    if not plan_tc or plan_tc == "Otro":
        return True
    if not ci_tc:
        return False
    if plan_tc == "All Particular":
        return ci_tc.startswith("Particular")
    if plan_tc == "All Empresariales":
        return ci_tc.startswith("Empresarial")
    if plan_tc == "Particular y Particular Mixto":
        return ci_tc in ("Particular", "Particular Mixto")
    if plan_tc == "Empresarial y Empresarial Mixtos":
        return ci_tc in ("Empresarial", "Empresarial Mixto")
    return ci_tc == plan_tc


# ----------------------------------------------------------------- biblia
def load_biblia(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)

    def rows(sheet):
        ws = wb[sheet]
        it = ws.iter_rows(values_only=True)
        hdr = [str(h or "").strip() for h in next(it)]
        out = []
        for r in it:
            if not r or r[0] in (None, ""):
                continue
            out.append({hdr[i]: r[i] for i in range(min(len(hdr), len(r)))})
        return out

    bib = {}
    for r in rows("Productos"):
        bib[str(r["Producto"]).strip()] = {
            "tipo_plan": r.get("Tipo de plan") or "",
            "tipo_contrato": r.get("Tipo de contrato") or "",
            "excedentes": [], "parentescos": [], "especies": [], "servicios": [],
        }
    for r in rows("Excedentes"):
        p = str(r["Producto"]).strip()
        if p in bib:
            bib[p]["excedentes"].append({"op": r.get("Condición edad"), "rango": str(r.get("Edad / rango") or ""), "valor": f2(r.get("Valor excedente"))})
    for r in rows("Parentescos"):
        p = str(r["Producto"]).strip()
        if p in bib:
            bib[p]["parentescos"].append({"fila": r.get("Fila"), "parentesco": str(r.get("Parentesco") or "").strip(),
                                          "cantidad": i2(r.get("Cantidad permitida"), 99),
                                          "edad_min": i2(r.get("Edad mínima"), 0), "edad_max": i2(r.get("Edad máxima"), 0)})
    for r in rows("Especies"):
        p = str(r["Producto"]).strip()
        if p in bib:
            bib[p]["especies"].append({"especie": str(r.get("Especie") or "").strip(), "valor": f2(r.get("Valor"))})
    for r in rows("Servicios adicionales"):
        p = str(r["Producto"]).strip()
        if p in bib:
            bib[p]["servicios"].append({"servicio": str(r.get("Servicio") or "").strip(), "valor": f2(r.get("Valor")),
                                        "basico": norm(r.get("Básico")) in ("SI", "S"),
                                        "auto": norm(r.get("Agregar automático al contrato")) in ("SI", "S")})
    wb.close()

    # Mapa global de sinónimos de parentesco usando la "Fila" (variantes dentro de un mismo producto)
    syn = {}
    for p, d in bib.items():
        by_fila = defaultdict(list)
        for pr in d["parentescos"]:
            by_fila[(p, pr["fila"])].append(norm(pr["parentesco"]))
        for _, names in by_fila.items():
            canon = next((n for n in names if "(" in n), names[0])
            for n in names:
                syn.setdefault(n, canon)
    base_syn = {"HIJA": "HIJO(A)", "HIJO": "HIJO(A)", "ESPOSA": "ESPOSO(A)", "ESPOSO": "ESPOSO(A)", "CONYUGE": "ESPOSO(A)",
                "MAMA": "MADRE", "PAPA": "PADRE", "NIETA": "NIETO(A)", "NIETO": "NIETO(A)", "HERMANA": "HERMANO(A)",
                "HERMANO": "HERMANO(A)", "SOBRINA": "SOBRINO(A)", "SOBRINO": "SOBRINO(A)", "TIA": "TIO(A)", "TIO": "TIO(A)",
                "SUEGRA": "SUEGRO(A)", "SUEGRO": "SUEGRO(A)", "ABUELA": "ABUELO(A)", "ABUELO": "ABUELO(A)",
                "PRIMA": "PRIMO(A)", "PRIMO": "PRIMO(A)", "NUERA": "NUERO(A)", "YERNO": "YERNO(A)",
                "COMPANERA": "COMPAÑERO(A)", "COMPANERO": "COMPAÑERO(A)", "TITULAR": "CONTRATANTE"}
    for k, v in base_syn.items():
        syn.setdefault(k, norm(v))
    return bib, syn


def canon_par(p, syn):
    n = norm(p)
    return syn.get(n, n)


# ----------------------------------------------------------------- SFUN
def make_session():
    s = requests.Session()
    r = s.post(f"{BASE_URL}/api/method/login", data={"usr": CFG["sfun_user"], "pwd": CFG["sfun_pass"]}, timeout=30)
    r.raise_for_status()
    if r.json().get("message") != "Logged In":
        raise RuntimeError("Login SFUN fallido")
    return s


def fetch(s, doctype, fields, filters, page=3000):
    out, start = [], 0
    q = requests.utils.quote(doctype)
    while True:
        for attempt in range(4):
            try:
                r = s.get(f"{BASE_URL}/api/resource/{q}", params={"fields": json.dumps(fields), "filters": json.dumps(filters),
                                                                   "limit_start": start, "limit_page_length": page}, timeout=120)
                r.raise_for_status()
                batch = r.json().get("data", [])
                break
            except Exception:
                if attempt == 3:
                    raise
                time.sleep(3 * (attempt + 1))
        out.extend(batch)
        if len(batch) < page:
            return out
        start += len(batch)


def fetch_attachments_docinfo(s, names, max_workers=10):
    """
    Obtiene los adjuntos (incluyendo /private/files/*_firmado*.pdf) usando
    frappe.desk.form.load.get_docinfo en paralelo, ya que /api/resource/File
    no devuelve archivos privados para este usuario en SFUN.
    """
    cookies = s.cookies.copy()
    headers = dict(s.headers)

    def _one(cid):
        sess = requests.Session()
        sess.cookies.update(cookies)
        sess.headers.update(headers)
        url = f"{BASE_URL}/api/method/frappe.desk.form.load.get_docinfo"
        for attempt in range(3):
            try:
                r = sess.get(url, params={"doctype": "Contrato inicial", "name": cid}, timeout=30)
                if r.status_code == 200:
                    atts = (r.json().get("docinfo") or {}).get("attachments") or []
                    return cid, atts
            except Exception:
                pass
            time.sleep(1.5 * (attempt + 1))
        return cid, []

    out = defaultdict(list)
    if not names:
        return out
    done = 0
    total = len(names)
    with ThreadPoolExecutor(max_workers=max_workers) as ex:
        futs = [ex.submit(_one, cid) for cid in names]
        for fut in as_completed(futs):
            cid, atts = fut.result()
            if atts:
                out[cid].extend(atts)
            done += 1
            if done % 100 == 0 or done == total:
                print(f"      Adjuntos consultados (docinfo): {done:,}/{total:,}", flush=True)
    return out


def fetch_plans(s):
    names = [x["name"] for x in fetch(s, "Plan", ["name"], [], 500)]
    plans = {}
    for n in names:
        r = s.get(f"{BASE_URL}/api/resource/Plan/{requests.utils.quote(n)}", timeout=30)
        if r.status_code == 200:
            d = r.json()["data"]
            d.pop("beneficios", None)
            d.pop("custom_beneficios_para_impresion", None)
            plans[n] = d
    return plans


def build_plan_param_summary(sp):
    """Resumen compacto de los parametros del Plan en SFUN para anexar a cada fila."""
    if not sp:
        return "Plan no encontrado en SFUN"
    parts = [
        "Inactivo" if int(sp.get("deshabilitado") or 0) else "Activo",
        sp.get("company") or "",
        f"Tipo:{sp.get('tipo_contrato') or '—'}",
    ]
    vm = f2(sp.get("valor_mensual"))
    if vm > 0:
        parts.append(f"Base:${vm:,.0f}")
    amin, amax, atot = i2(sp.get("afiliados_min"), 0), i2(sp.get("afiliados_max"), 0), i2(sp.get("afiliados_totales"), 0)
    exc_ok = int(sp.get("enables_exeed_benef_limit") or 0)
    parts.append(f"Af:{amin}-{atot or amax}" + ("(exc)" if exc_ok else ""))
    emin, emax = i2(sp.get("edad_min"), 0), i2(sp.get("edad_max"), 0)
    if emin or emax:
        parts.append(f"Ed:{emin}-{emax}")
    excs = sp.get("table_exedentes_values") or []
    if excs:
        es = ",".join(f"{r.get('old_range')}:${f2(r.get('value_ex')):,.0f}" for r in excs)
        parts.append(f"Exc:[{es}]")
    rests = sp.get("restrictions") or []
    if rests:
        rs = ",".join(f"{r.get('operator')} {r.get('edad_restrict')}" for r in rests)
        parts.append(f"Rest:[{rs}]")
    if int(sp.get("aplicar_condiciones_parentesco") or 0):
        parts.append(f"Par:{len(sp.get('parentescos_en_plan') or [])}")
    emx = i2(sp.get("edad_mascotas"), 0)
    if emx or int(sp.get("mascotas_incluidas") or 0):
        parts.append(f"Masc≤{emx}a")
    cans = sp.get("canales_plan") or []
    if cans:
        cs = ",".join(f"{c.get('canal')}{'(CI)' if int(c.get('tiene_ci') or 0) else ''}" for c in cans if c.get("canal"))
        parts.append(f"Can:[{cs}]")
    muns = len(sp.get("municipios_en_plan") or [])
    if muns:
        parts.append(f"Mun:{muns}")
    servs = sp.get("servicios_comple") or []
    if servs:
        n_auto = sum(1 for x in servs if int(x.get("agregar_aut_contrato") or 0))
        parts.append(f"Serv:{len(servs)}({n_auto} auto)")
    if int(sp.get("requiere_seguro_vida") or 0):
        parts.append("ReqSegVida")
    return " | ".join(p for p in parts if p)


def export_plan_catalog(plans, bib):
    """Exporta todos los parametros de los 41 planes de SFUN."""
    out = {}
    for pname, sp in sorted(plans.items()):
        in_bib = pname in bib
        out[pname] = {
            "name": pname,
            "url": f"{BASE_URL}/app/plan/{requests.utils.quote(pname)}",
            "en_biblia": in_bib,
            "company": sp.get("company") or "",
            "tipo_plan": sp.get("tipo_de_plan") or "",
            "tipo_contrato": sp.get("tipo_contrato") or "",
            "modalidad": sp.get("modalidad") or "",
            "deshabilitado": int(sp.get("deshabilitado") or 0),
            "valor_mensual": f2(sp.get("valor_mensual")),
            "cuota_inscripcion": f2(sp.get("cuota_inscripcion")),
            "porcentaje": f2(sp.get("porcentaje")),
            "meses_maximo": i2(sp.get("meses_maximo"), 0),
            "afiliados_min": i2(sp.get("afiliados_min"), 0),
            "afiliados_max": i2(sp.get("afiliados_max"), 0),
            "afiliados_totales": i2(sp.get("afiliados_totales"), 0),
            "permite_exceder": int(sp.get("enables_exeed_benef_limit") or 0),
            "benef_with_repatria": i2(sp.get("benef_with_repatria"), 0),
            "edad_min": i2(sp.get("edad_min"), 0),
            "edad_max": i2(sp.get("edad_max"), 0),
            "aplicar_parentesco": int(sp.get("aplicar_condiciones_parentesco") or 0),
            "admitir_par_no_conf": int(sp.get("admitir_parentescos_no_configurados") or 0),
            "validar_cant_par": int(sp.get("validar_cantidad_parentesco") or 0),
            "mascotas_incluidas": int(sp.get("mascotas_incluidas") or 0),
            "edad_mascotas": i2(sp.get("edad_mascotas"), 0),
            "edad_min_mascota_meses": i2(sp.get("edad_minima_mascota_meses"), 0),
            "peso_max_mascota": f2(sp.get("peso_maximo_mascota")),
            "cantidad_mascotas": i2(sp.get("cantidad_mascotas"), 0),
            "percent_discount_pet": f2(sp.get("percent_discount_pet")),
            "solo_especies_lista": int(sp.get("solo_especies_de_la_lista") or 0),
            "complementarios": int(sp.get("complementarios") or 0),
            "requiere_seguro_vida": int(sp.get("requiere_seguro_vida") or 0),
            "municipios": len(sp.get("municipios_en_plan") or []),
            "canales": [
                {"canal": c.get("canal"), "ci": int(c.get("tiene_ci") or 0)}
                for c in (sp.get("canales_plan") or []) if c.get("canal")
            ],
            "excedentes": [
                {"op": r.get("operator_value"), "rango": str(r.get("old_range") or ""), "valor": f2(r.get("value_ex"))}
                for r in (sp.get("table_exedentes_values") or [])
            ],
            "restricciones": [
                {"cantidad": i2(r.get("cantidad_beneficiarios_restrict"), 0), "op": r.get("operator"), "edad": str(r.get("edad_restrict") or "")}
                for r in (sp.get("restrictions") or [])
            ],
            "especies": [
                {"especie": e.get("especies"), "valor": f2(e.get("valor"))}
                for e in (sp.get("lista_especies") or []) if e.get("especies")
            ],
            "servicios": [
                {"servicio": x.get("complementarios"), "valor": f2(x.get("valor")),
                 "basico": bool(int(x.get("basico") or 0)), "auto": bool(int(x.get("agregar_aut_contrato") or 0))}
                for x in (sp.get("servicios_comple") or []) if x.get("complementarios")
            ],
            "parentescos": [
                {"parentesco": x.get("parentesco"), "cantidad": i2(x.get("cantidad"), 99),
                 "edad_min": i2(x.get("edad_minima"), 0), "edad_max": i2(x.get("edad_maxima"), 0)}
                for x in (sp.get("parentescos_en_plan") or []) if x.get("parentesco")
            ],
            "carencias": [
                {"edad_ini": i2(x.get("edad_inicial"), 0), "edad_fin": i2(x.get("edad_final"), 0), "dias": i2(x.get("dias_carencia"), 0)}
                for x in (sp.get("carencias_en_plan") or [])
            ],
            "resumen": build_plan_param_summary(sp),
        }
    return out


# ----------------------------------------------------------------- validación
def validar(ci, bib, syn, plans, benefs, mascotas, servs, today, firma_estado=None, dup_contratos=None, firma_nota=None):
    motivos = []

    def fail(pol, mot, det):
        motivos.append({"p": pol, "m": mot, "d": det})

    # ---------------- FIRMA DEL CLIENTE
    if firma_estado == SIN_FIRMA:
        fail(P_FIRMA, "Sin firma del cliente", "No hay firma digital (OTP/trazo), ni contrato firmado adjunto, ni soporte de firma física.")
    elif firma_estado == FIRMA_FISICA_SIN_SOPORTE:
        fail(P_FIRMA, "Marcado como firmado en físico sin soporte", "Está marcado 'Firmado en físico' pero no tiene el contrato firmado adjunto.")
    elif firma_estado == FIRMA_POR_VERIFICAR:
        fail(P_FIRMA, "Firma no verificada (adjunto sin clasificar)", "No tiene firma digital; tiene un adjunto (imagen/PDF) que puede ser el contrato físico firmado. Abrir el adjunto para confirmar.")
    elif firma_estado == FIRMA_ADJ_SIN:
        fail(P_FIRMA, "Adjunto SIN firma del cliente", firma_nota or "Se revisó el contrato físico adjunto y no tiene firma en la casilla del contratante.")
    elif firma_estado == FIRMA_ADJ_NO_CTO:
        fail(P_FIRMA, "Adjunto no es contrato", firma_nota or "El archivo adjunto no corresponde a un contrato firmado.")

    plan_name = (ci.get("plan") or "").strip()
    tipo_tx = ci.get("tipo_transaccion") or ""
    venta_nueva = tipo_tx == "Venta Nueva"
    ref = pdate(ci.get("creation")) or today
    nb = len(benefs)
    b = bib.get(plan_name)
    sp = plans.get(plan_name)
    calc = {}

    # ---------------- PRODUCTO (todos los planes de SFUN)
    if not plan_name:
        fail(P_PRODUCTO, "Sin producto asignado", "El contrato no tiene Producto Previsión.")
        return motivos, calc
    if sp is None:
        fail(P_PRODUCTO, "Producto no existe en SFUN", f"'{plan_name}' no se encontró en /app/plan de SFUN.")
        return motivos, calc
    if int(sp.get("deshabilitado") or 0):
        fail(P_PRODUCTO, "Producto deshabilitado en SFUN", f"'{plan_name}' está deshabilitado en SFUN.")
    sp_comp = (sp.get("company") or "").strip()
    ci_comp = (ci.get("company") or "").strip()
    if sp_comp and ci_comp and sp_comp != ci_comp:
        fail(P_PRODUCTO, "Compañía no coincide con el producto", f"Contrato '{ci_comp}' vs producto '{sp_comp}'.")
    tc_ref = sp.get("tipo_contrato") or (b or {}).get("tipo_contrato")
    if tc_ref and not tipo_contrato_ok(tc_ref, ci.get("convenio_empresarial")):
        fail(P_PRODUCTO, "Tipo de contrato no permitido", f"Tipo '{ci.get('convenio_empresarial') or 'vacío'}' no permitido; el producto exige '{tc_ref}'.")

    # Reglas efectivas: si está en biblia usa biblia (idéntica a SFUN), si no, usa el Plan directo de SFUN
    exc_rows = (b["excedentes"] if b else [
        {"op": r.get("operator_value"), "rango": str(r.get("old_range") or ""), "valor": f2(r.get("value_ex"))}
        for r in (sp.get("table_exedentes_values") or [])
    ])
    par_rows = (b["parentescos"] if b else [
        {"parentesco": str(r.get("parentesco") or "").strip(), "cantidad": i2(r.get("cantidad"), 99),
         "edad_min": i2(r.get("edad_minima"), 0), "edad_max": i2(r.get("edad_maxima"), 0)}
        for r in (sp.get("parentescos_en_plan") or []) if r.get("parentesco")
    ])
    esp_rows = (b["especies"] if b else [
        {"especie": str(e.get("especies") or "").strip(), "valor": f2(e.get("valor"))}
        for e in (sp.get("lista_especies") or []) if e.get("especies")
    ])
    serv_rows = (b["servicios"] if b else [
        {"servicio": str(x.get("complementarios") or "").strip(), "valor": f2(x.get("valor")),
         "basico": bool(int(x.get("basico") or 0)), "auto": bool(int(x.get("agregar_aut_contrato") or 0))}
        for x in (sp.get("servicios_comple") or []) if x.get("complementarios")
    ])
    es_solo_mascota_jr = (
        "MASCOTA" in norm(ci.get("convenio_empresarial"))
        and "JARDINES DEL RENACER" in norm(ci.get("company"))
        and nb == 0
    )
    es_masc_plan = (
        es_solo_mascota_jr
        or "MASCOTA" in norm(plan_name)
        or "MASCOTA" in norm(sp.get("tipo_contrato"))
        or norm(sp.get("tipo_de_plan")) == "MASCOTAS"
    )
    es_jardines_comp = "JARDINES DEL RENACER" in norm(ci_comp or sp_comp)
    es_plan_repatriacion = norm(plan_name) == "REPATRIACION"
    es_jardines_exequial = (
        es_jardines_comp
        and not es_masc_plan
        and not es_plan_repatriacion
        and norm(plan_name) != "RAICES"
    )

    # edades de beneficiarios
    ages = []
    for be in benefs:
        a = i2(be.get("edad_afiliacion"))
        if a is None:
            a = i2(be.get("edad"))
        if a is None and be.get("fecha_nacimiento"):
            a = age_at(pdate(be.get("fecha_nacimiento")), ref)
        ages.append(a)

    # ---------------- EXCEDENTES / EDAD (Plan SFUN / biblia)
    exc_esperado = 0.0
    if exc_rows and nb and not es_masc_plan:
        fuera = []
        top_exc_val = max((r["valor"] for r in exc_rows), default=0.0)
        low_exc_val = min((r["valor"] for r in exc_rows), default=0.0)
        all_nums = [int(x) for r in exc_rows for x in re.findall(r"\d+", r["rango"])]
        min_exc_age = min(all_nums) if all_nums else 0
        for be, a in zip(benefs, ages):
            if a is None:
                continue
            row = next((r for r in exc_rows if range_match(a, r["op"], r["rango"])), None)
            if row is None:
                fuera.append(f"{be.get('parentesco') or 'Benef.'} {a} años")
                # Sumar la tarifa del tramo extremo (ej. $6.000 para >85) para no duplicar un falso error de liquidación
                exc_esperado += low_exc_val if a < min_exc_age else top_exc_val
            else:
                exc_esperado += row["valor"]
        if fuera:
            rangos = ", ".join(f"{r['op']} {r['rango']}" for r in exc_rows)
            fail(P_EXCEDENTES, "Beneficiario fuera de los rangos de edad del producto",
                 f"{len(fuera)} fuera de rango ({rangos}): {', '.join(fuera[:4])}.")
    sin_edad = sum(1 for a in ages if a is None)
    if sin_edad and not es_masc_plan:
        fail(P_EXCEDENTES, "Beneficiario sin edad / fecha de nacimiento", f"{sin_edad} beneficiario(s) sin edad registrada.")

    # Restricciones especiales de edad (tabla restrictions en Plan SFUN)
    rests = sp.get("restrictions") or []
    if rests and nb and not es_masc_plan:
        for rest in rests:
            op = rest.get("operator")
            er = rest.get("edad_restrict")
            if norm(op) in ("MENOR A", "MENOR O IGUAL A", "ENTRE"):
                bad_r = [f"{be.get('parentesco') or 'Benef.'} {a}a" for be, a in zip(benefs, ages) if a is not None and not range_match(a, op, er)]
                if bad_r:
                    fail(P_EXCEDENTES, "Incumple restricción especial de edad del producto",
                         f"{len(bad_r)} incumplen '{op} {er}': {', '.join(bad_r[:4])}.")

    # Edad del titular (parámetro SFUN del plan)
    emin, emax = i2(sp.get("edad_min"), 0), i2(sp.get("edad_max"), 0)
    if (emin or emax) and nb and not es_masc_plan:
        edad_tit = age_at(pdate(ci.get("fecha_nacimiento")), ref)
        if edad_tit is None:
            for be, a in zip(benefs, ages):
                if norm(be.get("rol")) == "INSCRITO PRINCIPAL":
                    edad_tit = a
                    break
        if edad_tit is None:
            fail(P_EXCEDENTES, "Titular sin fecha de nacimiento", f"No se puede validar la edad del titular (rango {emin}-{emax}).")
        else:
            if emin and edad_tit < emin:
                fail(P_EXCEDENTES, "Edad del titular fuera de rango", f"Titular con {edad_tit} años; mínimo {emin}.")
            tope = emax
            if exc_rows:
                tops = [max(int(x) for x in re.findall(r"\d+", r["rango"])) for r in exc_rows if re.findall(r"\d+", r["rango"]) and norm(r["op"]) != "MAYOR A"]
                if tops and int(sp.get("enables_exeed_benef_limit") or 0):
                    tope = max(tope, max(tops))
            if tope and edad_tit > tope:
                fail(P_EXCEDENTES, "Edad del titular fuera de rango", f"Titular con {edad_tit} años; máximo {tope}.")

    # ---------------- PARENTESCOS (Plan SFUN / biblia)
    if int(sp.get("aplicar_condiciones_parentesco") or 0) == 1 and par_rows and nb and not es_masc_plan:
        allowed = {}
        for pr in par_rows:
            allowed[canon_par(pr["parentesco"], syn)] = pr
        admitir_no_conf = int(sp.get("admitir_parentescos_no_configurados") or 0)
        val_cant = int(sp.get("validar_cantidad_parentesco") or 0)
        cnt = Counter()
        no_perm, sin_par = [], 0
        for be in benefs:
            raw = be.get("parentesco")
            if not raw:
                sin_par += 1
                continue
            c = canon_par(raw, syn)
            cnt[c] += 1
            if not admitir_no_conf and c not in allowed and c not in no_perm:
                no_perm.append(c)
        if sin_par and not admitir_no_conf:
            fail(P_PARENTESCOS, "Beneficiario sin parentesco", f"{sin_par} beneficiario(s) sin parentesco.")
        if no_perm:
            fail(P_PARENTESCOS, "Parentesco no permitido en el producto", f"No configurados en '{plan_name}': {', '.join(no_perm[:5])}.")
        if val_cant:
            exced = [f"{k}: {v} (máx {allowed[k]['cantidad']})" for k, v in cnt.items() if k in allowed and allowed[k]["cantidad"] and v > allowed[k]["cantidad"]]
            if exced:
                fail(P_PARENTESCOS, "Excede cantidad permitida por parentesco", "; ".join(exced[:4]))
        fuera_par = []
        for be, a in zip(benefs, ages):
            c = canon_par(be.get("parentesco"), syn)
            pr = allowed.get(c)
            if pr and a is not None and ((pr["edad_min"] and a < pr["edad_min"]) or (pr["edad_max"] and a > pr["edad_max"])):
                fuera_par.append(f"{c} {a} años ({pr['edad_min']}-{pr['edad_max']})")
        if fuera_par:
            fail(P_PARENTESCOS, "Edad no permitida para el parentesco", "; ".join(fuera_par[:4]))

    # ---------------- ESPECIES / MASCOTAS (Plan SFUN / biblia + Circular 001-25 Jardines)
    masc_esperado = 0.0
    masc_tarifa_unit = None
    if mascotas:
        esp_map = {norm(e["especie"]): e for e in esp_rows}
        if not esp_rows:
            fail(P_ESPECIES, "Producto no admite mascotas", f"'{plan_name}' no tiene especies configuradas y el contrato trae {len(mascotas)} mascota(s).")
        else:
            bad = sorted({norm(m.get("especie")) or "SIN ESPECIE" for m in mascotas if norm(m.get("especie")) not in esp_map})
            if bad and (b is not None or int(sp.get("solo_especies_de_la_lista") or 0)):
                fail(P_ESPECIES, "Especie no permitida en el producto", f"Especie(s) {', '.join(bad)} no permitidas (permitidas: {', '.join(esp_map)}).")
            if es_jardines_exequial and nb > 0:
                # Circular N.º 001-25 Jardines del Renacer:
                # 1-4 beneficiarios: $7.000 | 5-7 beneficiarios: $5.000 | 8+ beneficiarios: $4.000
                masc_tarifa_unit = 7000.0 if nb <= 4 else (5000.0 if nb <= 7 else 4000.0)
                masc_esperado = masc_tarifa_unit * len(mascotas)
            else:
                masc_esperado = sum(esp_map.get(norm(m.get("especie")), {"valor": 0})["valor"] for m in mascotas)
        # Circular 001-25: edad máxima de mascotas en Plan Jardines = 10 años
        emx = 10 if es_jardines_exequial else (i2(sp.get("edad_mascotas"), 0) or (9 if es_solo_mascota_jr else 0))
        if emx:
            viejas = []
            for m in mascotas:
                e = f2(m.get("edad"), -1)
                if e < 0:
                    continue
                anos = e / 12.0 if "MES" in norm(m.get("custom_unidad_de_edad")) else e
                if anos > emx:
                    viejas.append(f"{m.get('nombre_mascota') or 'Mascota'} ({e:g} {m.get('custom_unidad_de_edad') or 'años'})")
            if viejas:
                fail(P_ESPECIES, "Edad de mascota fuera de rango", f"Máximo {emx} años: {', '.join(viejas[:3])}.")
    elif es_masc_plan:
        fail(P_ESPECIES, "Producto de mascotas sin mascotas", f"'{plan_name}' es de mascotas y no tiene mascotas registradas.")

    # ---------------- SERVICIOS ADICIONALES (Plan SFUN / biblia + Circular 001-25)
    comp_esperado = 0.0
    if serv_rows:
        bmap = {serv_key(x["servicio"]): x for x in serv_rows}
        keys = [serv_key(x.get("servicio")) for x in servs]
        if venta_nueva and nb and not es_masc_plan:
            falt = []
            for x in serv_rows:
                if not x["auto"]:
                    continue
                k = serv_key(x["servicio"])
                ok = any(is_destino_final(kk) for kk in keys) if is_destino_final(k) else k in keys
                if not ok and x["servicio"] not in falt:
                    falt.append(x["servicio"])
            if falt:
                fail(P_SERVICIOS, "Falta servicio obligatorio", f"Servicios automáticos faltantes: {', '.join(falt)}.")
        no_perm, dup, val_dif = [], [], []
        seen = Counter()
        for x, k in zip(servs, keys):
            seen[(k, int(x.get("grupo_familiar") or 0))] += 1
            if k not in bmap:
                if x.get("servicio") not in no_perm:
                    no_perm.append(x.get("servicio"))
                continue
            bv = bmap[k]["valor"]
            is_rep = "repatriacion" in k or "expatriacion" in k
            is_aux = "auxilio" in k
            # Circular 001-25: Repatriación/Expatriación tarifas oficiales
            if is_rep and es_jardines_comp:
                if "restodelmundo" in k or "oceania" in k or "africa" in k or "asia" in k:
                    bv = 25000.0 if es_plan_repatriacion else 20000.0
                else:
                    bv = 20000.0 if es_plan_repatriacion else 15000.0
            if venta_nueva and abs(f2(x.get("valor")) - bv) >= 1:
                val_dif.append(f"{x.get('servicio')} ${f2(x.get('valor')):,.0f} (plan ${bv:,.0f})")
            # Regla clave Circular 001-25: servicios adicionales se liquidan por cada integrante,
            # EXCEPTO auxilio económico y repatriación/expatriación.
            mult = 1 if (is_rep or is_aux) else (nb if int(x.get("grupo_familiar") or 0) else 1)
            comp_esperado += bv * mult
        for (k, gf), c in seen.items():
            if c > 1 and gf == 1 and "repatriacion" not in k and "expatriacion" not in k:
                dup.append(next((x.get("servicio") for x in servs if serv_key(x.get("servicio")) == k), k))
        if no_perm:
            fail(P_SERVICIOS, "Servicio no permitido en el producto", f"No existen en '{plan_name}': {', '.join(no_perm[:5])}.")
        if dup:
            fail(P_SERVICIOS, "Servicio duplicado", f"Repetidos: {', '.join(dup[:4])}.")
        if val_dif:
            fail(P_SERVICIOS, "Valor de servicio distinto al producto", "; ".join(val_dif[:4]))
    elif servs and not serv_rows:
        fail(P_SERVICIOS, "Producto no admite servicios adicionales", f"'{plan_name}' no tiene servicios adicionales configurados y el contrato trae {len(servs)}.")

    # ---------------- CÁLCULO VALOR TOTAL ESPERADO Y LIQUIDACIÓN
    v_exc = f2(ci.get("valor_adicional_afiliados"))
    v_comp = f2(ci.get("valor_complementarios"))
    v_masc = f2(ci.get("valor_mascotas"))
    v_seg = f2(ci.get("valor_seguro_contratante"))
    v_aj = f2(ci.get("ajuste_total"))
    v_aj_neg = f2(ci.get("ajuste_nagativo"))
    v_desc = f2(ci.get("val_descuento"))
    v_tot = f2(ci.get("valor_total"))
    vm_ci = f2(ci.get("valor_mensual"))
    vm_plan = f2(sp.get("valor_mensual"))

    if es_masc_plan and vm_plan > 0:
        n_m = max(len(mascotas), 1)
        cant_incl = i2(sp.get("cantidad_mascotas"), 1) or 1
        desc_pet = f2(sp.get("percent_discount_pet"))
        base_esp = vm_plan + max(0, n_m - cant_incl) * vm_plan * (1.0 - desc_pet / 100.0)
    elif vm_ci > 0 or vm_plan > 0:
        base_esp = vm_ci if vm_ci > 0 else vm_plan
    else:
        base_esp = 0.0

    exc_e = exc_esperado if (exc_rows and nb and not es_masc_plan) else (0.0 if es_masc_plan else v_exc)
    comp_e = comp_esperado if (serv_rows and servs and not es_masc_plan) else v_comp
    # En plan Repatriacion (sin plan exequial), si ya trae filas de servicio Repatriacion, evitar doble cobro con Exc
    if es_plan_repatriacion and comp_e > 0 and exc_e > 0:
        exc_e = 0.0
    masc_e = masc_esperado if (mascotas and esp_rows and not (es_masc_plan and vm_plan > 0)) else (0.0 if base_esp > 0 else v_masc)
    val_esp = max(0.0, base_esp + exc_e + comp_e + masc_e + v_seg - v_desc)

    dparts = []
    if base_esp:
        dparts.append(f"Base:${base_esp:,.0f}")
    if exc_e:
        dparts.append(f"Exc:${exc_e:,.0f}")
    if comp_e:
        dparts.append(f"Serv:${comp_e:,.0f}")
    if masc_e:
        if masc_tarifa_unit is not None:
            dparts.append(f"Masc:${masc_e:,.0f}({len(mascotas)}x${masc_tarifa_unit:,.0f})")
        else:
            dparts.append(f"Masc:${masc_e:,.0f}")
    if v_seg:
        dparts.append(f"Aux:${v_seg:,.0f}")
    if v_desc:
        dparts.append(f"Desc:-${v_desc:,.0f}")
    desg_txt = " + ".join(dparts) if dparts else "—"

    # Validación Circular 001-25: Auxilio económico (máx 60 años del titular, $1.000 por millón)
    if es_jardines_exequial and venta_nueva and v_seg > 0:
        edad_tit_aux = age_at(pdate(ci.get("fecha_nacimiento")), ref)
        if edad_tit_aux is None:
            for be, a in zip(benefs, ages):
                if norm(be.get("rol")) == "INSCRITO PRINCIPAL":
                    edad_tit_aux = a
                    break
        if edad_tit_aux is not None and edad_tit_aux > 60:
            fail(P_EXCEDENTES, "Auxilio económico fuera de edad máxima", f"Titular con {edad_tit_aux} años (máximo 60 años para auxilio económico de ${v_seg:,.0f}).")
        if abs(v_seg % 1000.0) >= 1:
            fail(P_LIQUIDACION, "Auxilio económico no es múltiplo de $1.000", f"Auxilio registrado en ${v_seg:,.0f} (Circular 001-25: $1.000 por cada millón).")

    dif_total = (v_tot - val_esp) if (venta_nueva and v_tot > 0 and abs(v_tot - val_esp) >= TOL) else 0.0
    calc = {
        "exc_esp": exc_e, "exc_sfun": v_exc, "comp_esp": comp_e, "comp_sfun": v_comp,
        "masc_esp": masc_e, "masc_sfun": v_masc, "val_esp": val_esp,
        "desglose": desg_txt, "dif": dif_total,
    }

    if venta_nueva:
        if v_tot <= 0:
            fail(P_LIQUIDACION, "Valor total en $0", "El contrato tiene valor total $0.")
        elif abs(v_tot - val_esp) >= TOL:
            d = v_tot - val_esp
            etq = " (cobro de menos)" if d < 0 else " (cobro de más)"
            aj_txt = f" | Ajuste SFUN: ${v_aj:,.0f}" if v_aj else ""
            fail(
                P_LIQUIDACION,
                "Valor total mal liquidado" + etq,
                f"Valor total SFUN ${v_tot:,.0f} vs esperado ${val_esp:,.0f} (diferencia {d:+,.0f}). [{desg_txt}{aj_txt}]",
            )

    # ---------------- PARÁMETROS SFUN
    canales = {(c.get("canal") or "").strip(): int(c.get("tiene_ci") or 0) for c in (sp.get("canales_plan") or []) if c.get("canal")}
    canal = (ci.get("canales") or "").strip()
    if canales:
        if not canal:
            fail(P_SFUN, "Canal no especificado", f"Canales permitidos: {', '.join(sorted(canales))}.")
        elif canal not in canales:
            fail(P_SFUN, "Canal no permitido para el producto", f"Canal '{canal}' no habilitado (permitidos: {', '.join(sorted(canales))}).")
    if dup_contratos:
        fail(
            P_SFUN,
            "Titular ya tiene contrato en la misma compañía",
            f"La cédula del titular ya registra otro(s) contrato(s) en {ci_comp}: {', '.join(sorted(dup_contratos)[:5])}.",
        )
    amin = i2(sp.get("afiliados_min"), 0)
    if amin and not es_masc_plan and nb < amin:
        fail(P_SFUN, "Beneficiarios por debajo del mínimo", f"Tiene {nb}; mínimo {amin}.")
    atot = i2(sp.get("afiliados_totales"), 0)
    amax = i2(sp.get("afiliados_max"), 0)
    perm_exc = int(sp.get("enables_exeed_benef_limit") or 0)
    if atot and not es_masc_plan and nb > atot:
        fail(P_SFUN, "Excede afiliados totales", f"Tiene {nb}; máximo {atot}.")
    elif amax and not perm_exc and not es_masc_plan and nb > amax:
        fail(P_SFUN, "Excede afiliados máximos incluidos", f"Tiene {nb}; máximo sin excedentes {amax}.")
    munis = {(m.get("municipio") or "").strip() for m in (sp.get("municipios_en_plan") or []) if m.get("municipio")}
    if munis:
        mc, mv = (ci.get("municipio") or "").strip(), (ci.get("custom_ciudad_de_venta") or "").strip()
        if mc not in munis and mv not in munis:
            fail(P_SFUN, "Municipio fuera de cobertura", f"Municipio '{mc or mv or 'vacío'}' no habilitado para '{plan_name}'.")
    if not (ci.get("titular") or "").strip():
        fail(P_SFUN, "Sin titular", "No tiene contratante.")
    if not (ci.get("tax_id") or "").strip():
        fail(P_SFUN, "Sin cédula del titular", "El titular no tiene documento.")
    if int(sp.get("requiere_seguro_vida") or 0) and venta_nueva and f2(ci.get("valor_seguro_contratante")) <= 0:
        fail(P_SFUN, "Falta seguro de vida obligatorio", "El producto exige seguro de vida.")
    return motivos, calc


# ----------------------------------------------------------------- comparación biblia vs SFUN
def diferencias_config(bib, syn, plans):
    out = []

    def add(prod, pol, campo, biblia, sfun):
        out.append({"producto": prod, "politica": pol, "campo": campo, "biblia": biblia, "sfun": sfun})

    for prod, b in sorted(bib.items()):
        sp = plans.get(prod)
        if not sp:
            add(prod, P_PRODUCTO, "Producto", "Activo", "No existe en SFUN")
            continue
        if int(sp.get("deshabilitado") or 0):
            add(prod, P_PRODUCTO, "Estado", "Activo", "Deshabilitado")
        if (b["tipo_contrato"] or "") != (sp.get("tipo_contrato") or ""):
            add(prod, P_PRODUCTO, "Tipo de contrato", b["tipo_contrato"], sp.get("tipo_contrato"))
        if (b["tipo_plan"] or "") != (sp.get("tipo_de_plan") or ""):
            add(prod, P_PRODUCTO, "Tipo de plan", b["tipo_plan"], sp.get("tipo_de_plan"))
        be = {(norm(r["op"]), r["rango"].strip()): r["valor"] for r in b["excedentes"]}
        se = {(norm(r.get("operator_value")), str(r.get("old_range") or "").strip()): f2(r.get("value_ex")) for r in (sp.get("table_exedentes_values") or [])}
        for k in sorted(set(be) | set(se)):
            if be.get(k) != se.get(k):
                add(prod, P_EXCEDENTES, f"Excedente {k[0].title()} {k[1]}", be.get(k, "—"), se.get(k, "—"))
        bp = {canon_par(r["parentesco"], syn): r["cantidad"] for r in b["parentescos"]}
        spp = {canon_par(r.get("parentesco"), syn): i2(r.get("cantidad"), 99) for r in (sp.get("parentescos_en_plan") or [])}
        for k in sorted(set(bp) | set(spp)):
            if k not in spp:
                add(prod, P_PARENTESCOS, f"Parentesco {k}", f"Permitido ({bp[k]})", "No configurado")
            elif k not in bp:
                add(prod, P_PARENTESCOS, f"Parentesco {k}", "No está en la biblia", f"Configurado ({spp[k]})")
            elif bp[k] != spp[k]:
                add(prod, P_PARENTESCOS, f"Cantidad {k}", bp[k], spp[k])
        bs = {norm(r["especie"]): r["valor"] for r in b["especies"]}
        ss = {norm(r.get("especies")): f2(r.get("valor")) for r in (sp.get("lista_especies") or [])}
        for k in sorted(set(bs) | set(ss)):
            if bs.get(k) != ss.get(k):
                add(prod, P_ESPECIES, f"Especie {k}", bs.get(k, "—"), ss.get(k, "—"))
        bv = {serv_key(r["servicio"]): r for r in b["servicios"]}
        sv = {serv_key(r.get("complementarios")): r for r in (sp.get("servicios_comple") or [])}
        for k in sorted(set(bv) | set(sv)):
            x, y = bv.get(k), sv.get(k)
            name = (x or {}).get("servicio") or (y or {}).get("complementarios")
            if not y:
                add(prod, P_SERVICIOS, f"Servicio {name}", f"${x['valor']:,.0f}", "No configurado")
            elif not x:
                add(prod, P_SERVICIOS, f"Servicio {name}", "No está en la biblia", f"${f2(y.get('valor')):,.0f}")
            else:
                if abs(x["valor"] - f2(y.get("valor"))) >= 1:
                    add(prod, P_SERVICIOS, f"Valor {name}", f"${x['valor']:,.0f}", f"${f2(y.get('valor')):,.0f}")
                if x["auto"] != bool(int(y.get("agregar_aut_contrato") or 0)):
                    add(prod, P_SERVICIOS, f"Automático {name}", "Sí" if x["auto"] else "No", "Sí" if int(y.get("agregar_aut_contrato") or 0) else "No")
    return out


def tramo(dias):
    if dias is None:
        return "Sin fecha"
    if dias <= 7:
        return "0-7 días"
    if dias <= 30:
        return "8-30 días"
    if dias <= 90:
        return "31-90 días"
    if dias <= 365:
        return "91-365 días"
    return "Más de 1 año"


def parse_user_date(txt):
    s = (txt or "").strip()
    if not s:
        return ""
    if s.lower() in ("todas", "todo", "all", "ninguna", "0"):
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.datetime.strptime(s, fmt).date().isoformat()
        except ValueError:
            pass
    raise ValueError(f"Fecha inválida '{s}'. Usa YYYY-MM-DD o DD/MM/YYYY (ej: 2026-11-01 o 01/11/2026).")


# ----------------------------------------------------------------- main
def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--desde", default=None, help="Fecha desde (YYYY-MM-DD o DD/MM/YYYY, o 'todas')")
    parser.add_argument("--hasta", default=None, help="Fecha hasta (YYYY-MM-DD o DD/MM/YYYY, o 'todas')")
    parser.add_argument("--pedir-fechas", action="store_true", help="Solicitar fecha desde y hasta por consola")
    args = parser.parse_args()

    f_desde = (CFG.get("fecha_desde") or "").strip()
    f_hasta = (CFG.get("fecha_hasta") or "").strip()

    if args.pedir_fechas:
        print("", flush=True)
        print("  Ingresa el rango de fechas de creación (YYYY-MM-DD o DD/MM/YYYY).", flush=True)
        print("  Presiona Enter para dejar el valor entre corchetes, o escribe 'todas' para traer todo.", flush=True)
        while True:
            try:
                raw_d = input(f"  Fecha DESDE [{f_desde or 'todas'}]: ").strip()
                if raw_d:
                    val_d = parse_user_date(raw_d)
                    f_desde = "" if val_d is None else val_d
                break
            except ValueError as err:
                print(f"  [!] {err}", flush=True)
        while True:
            try:
                raw_h = input(f"  Fecha HASTA [{f_hasta or 'todas'}]: ").strip()
                if raw_h:
                    val_h = parse_user_date(raw_h)
                    f_hasta = "" if val_h is None else val_h
                break
            except ValueError as err:
                print(f"  [!] {err}", flush=True)
        print("", flush=True)

    if args.desde is not None:
        val_d = parse_user_date(args.desde)
        f_desde = "" if val_d is None else val_d
    if args.hasta is not None:
        val_h = parse_user_date(args.hasta)
        f_hasta = "" if val_h is None else val_h

    t0 = time.time()
    today = datetime.date.today()
    print("[1/6] Leyendo biblia de productos...", flush=True)
    bib, syn = load_biblia(BIBLIA_PATH)
    print(f"      {len(bib)} productos en la biblia.", flush=True)

    print("[2/6] Descargando parámetros de productos (Plan) en SFUN...", flush=True)
    s = make_session()
    plans = fetch_plans(s)
    print(f"      {len(plans)} planes.", flush=True)

    F = [["fase_venta", "=", "Pendiente de validación"], ["docstatus", "=", 0]]
    if f_desde:
        F.append(["creation", ">=", f"{f_desde} 00:00:00"])
    if f_hasta:
        F.append(["creation", "<=", f"{f_hasta} 23:59:59"])
    rango_txt = f" ({f_desde or '...'} a {f_hasta or '...'})" if (f_desde or f_hasta) else " (todas las fechas)"
    print(f"[3/6] Descargando contratos iniciales 'Pendiente de validación'{rango_txt}...", flush=True)
    cis = fetch(s, "Contrato inicial", [
        "name", "creation", "company", "convenio_empresarial", "tipo_transaccion", "canales", "plan", "vendedor", "contrato",
        "regional", "custom_regional_de_la_venta", "sede", "municipio", "custom_ciudad_de_venta", "titular", "tax_id", "phone", "address_display", "contratante_display",
        "fecha_nacimiento", "valor_mensual", "valor_total", "valor_adicional_afiliados", "valor_complementarios", "valor_mascotas",
        "ajuste_total", "ajuste_nagativo", "val_descuento", "cuota_inscripcion", "valor_seguro_contratante",
        "firmado_en_fisico", "soporte_firma_fisica", "copia_de_contrato", "huella_firma", "fecha_firma_fisica"], F)
    print(f"      {len(cis):,} contratos.", flush=True)

    print("      Revisando firmas digitales y adjuntos...", flush=True)
    con_trazo = {r["name"] for r in fetch(s, "Contrato inicial", ["name"], F + [["firma_contratante", "is", "set"]], 5000)}
    names = [c["name"] for c in cis]
    FILES = fetch_attachments_docinfo(s, names, max_workers=10)
    print(f"      Con firma de trazo: {len(con_trazo):,} | Contratos con adjuntos: {len(FILES):,} ({sum(map(len, FILES.values())):,} archivos)", flush=True)

    print("[4/6] Descargando beneficiarios, mascotas y servicios adicionales...", flush=True)
    B, M, S = defaultdict(list), defaultdict(list), defaultdict(list)
    for r in fetch(s, "Contrato inicial", ["name", "`tabAfiliado contrato inicial`.rol", "`tabAfiliado contrato inicial`.parentesco",
                                           "`tabAfiliado contrato inicial`.edad", "`tabAfiliado contrato inicial`.edad_afiliacion",
                                           "`tabAfiliado contrato inicial`.fecha_nacimiento", "`tabAfiliado contrato inicial`.documento"], F, 5000):
        if any(r.get(k) is not None for k in ("rol", "parentesco", "edad", "edad_afiliacion", "fecha_nacimiento", "documento")):
            B[r["name"]].append(r)
    for r in fetch(s, "Contrato inicial", ["name", "`tabMascotas Contrato`.nombre_mascota", "`tabMascotas Contrato`.edad",
                                           "`tabMascotas Contrato`.custom_unidad_de_edad", "`tabMascotas Contrato`.especie"], F, 5000):
        if any(r.get(k) is not None for k in ("nombre_mascota", "edad", "especie")):
            M[r["name"]].append(r)
    for r in fetch(s, "Contrato inicial", ["name", "`tabComplementario contrato inicial`.servicio", "`tabComplementario contrato inicial`.valor",
                                           "`tabComplementario contrato inicial`.grupo_familiar"], F, 5000):
        if r.get("servicio"):
            S[r["name"]].append(r)
    print(f"      Beneficiarios: {sum(map(len, B.values())):,} | Mascotas: {sum(map(len, M.values())):,} | Servicios: {sum(map(len, S.values())):,}", flush=True)

    print("      Revisando duplicidad de contratos activos en Previsión por cédula y compañía (Venta Nueva)...", flush=True)
    def norm_tid(val):
        return re.sub(r"[^0-9A-Za-z]", "", str(val or "")).upper()

    vn_tids_raw = set()
    for ci in cis:
        if (ci.get("tipo_transaccion") or "") == "Venta Nueva":
            raw_t = str(ci.get("tax_id") or "").strip()
            kt = norm_tid(raw_t)
            comp = (ci.get("company") or "").strip()
            if kt and comp:
                vn_tids_raw.add(raw_t)
    activos_by_key = defaultdict(list)  # (comp, kt) -> list of (contrato_name, contrato_inicial)
    vn_tids_list = sorted(vn_tids_raw)
    for i in range(0, len(vn_tids_list), 200):
        lote = vn_tids_list[i:i + 200]
        for ct in fetch(
            s,
            "Contrato",
            ["name", "company", "tax_id", "contrato_inicial"],
            [
                ["tax_id", "in", lote],
                ["estado_contrato", "!=", "Retirado"],
                ["estado_de_venta", "not in", ["Enviar a Retiro", "Anulado"]],
            ],
            2000,
        ):
            kt = norm_tid(ct.get("tax_id"))
            comp = (ct.get("company") or "").strip()
            if kt and comp:
                activos_by_key[(comp, kt)].append((ct.get("name") or "", ct.get("contrato_inicial") or ""))
    print(f"      Cédulas Venta Nueva revisadas: {len(vn_tids_list):,} | Coincidencias activas en Previsión: {len(activos_by_key):,}", flush=True)

    def clean_addr(html):
        s = re.sub(r"<br\s*/?>", ", ", str(html or ""), flags=re.I)
        s = re.sub(r"<[^>]+>", " ", s)
        s = re.sub(r"(?:Tel[eé]fono|Correo\s+electr[oó]nico)\s*:.*$", "", s, flags=re.I | re.S)
        s = re.sub(r"\s*,\s*(?:,\s*)+", ", ", s)
        return re.sub(r"\s+", " ", s).strip(" ,")

    print("      Consultando jefes inmediatos de asesores (Sales Person)...", flush=True)
    jefe_by_vend = {}
    for sp_row in fetch(s, "Sales Person", ["name", "parent_sales_person"], [], 5000):
        nm = (sp_row.get("name") or "").strip()
        par = (sp_row.get("parent_sales_person") or "").strip()
        if nm:
            jefe_by_vend[nm] = par
    print(f"      Asesores cargados: {len(jefe_by_vend):,}", flush=True)

    firmas_verif = {}
    if os.path.exists(FIRMAS_VERIF_PATH):
        with open(FIRMAS_VERIF_PATH, encoding="utf-8") as fv:
            firmas_verif = json.load(fv)
        print(f"      Firmas físicas verificadas cargadas: {len(firmas_verif):,}", flush=True)

    print("[5/6] Validando contra la biblia y parámetros SFUN...", flush=True)
    records = []
    pii_map = {}
    for ci in cis:
        cid = ci["name"]
        firma, adj = clasificar_firma(ci, FILES.get(cid, []), cid in con_trazo)
        firma_nota = ""
        if cid in firmas_verif and firma not in FIRMAS_OK:
            firma = firmas_verif[cid].get("estado") or firma
            firma_nota = firmas_verif[cid].get("nota") or ""
        dup_ctos = set()
        if (ci.get("tipo_transaccion") or "") == "Venta Nueva":
            kt = norm_tid(ci.get("tax_id"))
            comp = (ci.get("company") or "").strip()
            own_cto = (ci.get("contrato") or "").strip()
            if kt and comp:
                for cname, cci in activos_by_key.get((comp, kt), []):
                    if cname and cname != own_cto and cci != cid:
                        dup_ctos.add(f"{cname} (activo)")
        motivos, calc = validar(ci, bib, syn, plans, B.get(cid, []), M.get(cid, []), S.get(cid, []), today, firma, dup_ctos, firma_nota)
        fc = pdate(ci.get("creation"))
        dias = (today - fc).days if fc else None
        reg = (ci.get("regional") or ci.get("custom_regional_de_la_venta") or "").strip() or "Sin Regional"
        pii = {
            "tit": (ci.get("titular") or "").strip(),
            "ced": (ci.get("tax_id") or "").strip(),
            "tel": (ci.get("phone") or "").strip(),
            "dir": clean_addr(ci.get("address_display") or ci.get("contratante_display")),
        }
        pii_map[cid] = pii
        vend_nm = (ci.get("vendedor") or "Sin vendedor").strip()
        jefe_nm = jefe_by_vend.get(vend_nm) or "Sin jefe asignado"
        rec = {
            "id": cid, "f": str(ci.get("creation") or "")[:10], "dias": dias, "tramo": tramo(dias),
            "emp": (ci.get("company") or "Sin compañía").strip(), "reg": reg, "sede": (ci.get("sede") or "").strip(),
            "prod": (ci.get("plan") or "Sin producto").strip(), "vend": vend_nm, "jefe": jefe_nm,
            "tipo": ci.get("tipo_transaccion") or "Sin tipo", "canal": (ci.get("canales") or "Sin canal").strip(),
            "valor": round(f2(ci.get("valor_total"))), "val_esp": round(calc.get("val_esp", 0)), "desg": calc.get("desglose", "—"), "ajuste": round(f2(ci.get("ajuste_total"))),
            "nb": len(B.get(cid, [])), "nm": len(M.get(cid, [])), "ns": len(S.get(cid, [])),
            "ok": 0 if motivos else 1, "mot": motivos, "dif": round(calc.get("dif", 0)),
            "firma": firma, "firma_nota": firma_nota, "url": contrato_url(cid), "adj": adj,
        }
        if INCLUIR_PERSONALES:
            rec.update(pii)
        records.append(rec)

    tot = len(records)
    ok = sum(r["ok"] for r in records)
    print(f"      TOTAL {tot:,} | CUMPLE {ok:,} ({ok/max(tot,1)*100:.1f}%) | NO CUMPLE {tot-ok:,}", flush=True)
    print("      Firma:", dict(Counter(r["firma"] for r in records).most_common()), flush=True)
    pc, mc = Counter(), Counter()
    for r in records:
        for p in {m["p"] for m in r["mot"]}:
            pc[p] += 1
        for m in {(m["p"], m["m"]) for m in r["mot"]}:
            mc[m] += 1
    print("      Por política:", dict(pc.most_common()), flush=True)
    for (p, m), v in mc.most_common(25):
        print(f"        [{p}] {m}: {v:,}", flush=True)

    print("[6/6] Generando docs/data.js...", flush=True)
    planes_catalogo = export_plan_catalog(plans, bib)
    payload = {
        "generado": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "fase": "Pendiente de validación", "politicas": POLITICAS, "sfun_url": BASE_URL,
        "firmas": [FIRMA_DIGITAL_OTP, FIRMA_DIGITAL_TRAZO, FIRMA_FISICA, FIRMA_FISICA_VERIFICADA, FIRMA_POR_VERIFICAR, FIRMA_FISICA_SIN_SOPORTE, FIRMA_ADJ_SIN, FIRMA_ADJ_NO_CTO, SIN_FIRMA],
        "records": records, "planes": planes_catalogo,
        "diferencias": diferencias_config(bib, syn, plans),
    }
    js = "window.DATA = " + json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + ";\n"
    with open(os.path.join(DOCS_DIR, "data.js"), "w", encoding="utf-8") as f:
        f.write(js)
    try:
        from exportar_excel import build_excel
        build_excel(payload, pii_map=pii_map)
    except Exception as ex:
        print(f"[WARN] No se pudo generar Excel: {ex}", flush=True)
    print(f"OK | docs/data.js {len(js)/1048576:.2f} MB | {time.time()-t0:.1f}s", flush=True)


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"[ERROR] {e}", flush=True)
        sys.exit(1)
