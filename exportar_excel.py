import json
import os
from collections import Counter, defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

BASE = os.path.dirname(os.path.abspath(__file__))
DATA_JS = os.path.join(BASE, "docs", "data.js")
OUT_XLSX = os.path.join(BASE, "Validacion_Ventas_Pendientes.xlsx")

FIRMA_OK = {"Firma digital OTP", "Firma digital (trazo)", "Firma física con soporte", "Firma física verificada"}

HDR_FILL = PatternFill("solid", fgColor="1E3A5F")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
OK_FILL = PatternFill("solid", fgColor="DCFCE7")
OK_FONT = Font(color="16A34A", bold=True)
BAD_FILL = PatternFill("solid", fgColor="FEE2E2")
BAD_FONT = Font(color="DC2626", bold=True)
WARN_FILL = PatternFill("solid", fgColor="FEF3C7")
WARN_FONT = Font(color="D97706", bold=True)
LINK_FONT = Font(color="2563EB", underline="single")
SUB_FILL = PatternFill("solid", fgColor="E5E7EB")
BOLD = Font(bold=True)


def style_header(ws, row=1):
    for cell in ws[row]:
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.freeze_panes = f"A{row+1}"
    ws.auto_filter.ref = ws.dimensions


def auto_width(ws, max_w=55):
    for col in ws.columns:
        letter = col[0].column_letter
        mx = max((len(str(c.value or "")) for c in col[:200]), default=10)
        ws.column_dimensions[letter].width = min(max(mx + 2, 10), max_w)


def build_excel(payload=None, out_path=OUT_XLSX, pii_map=None):
    pii_map = pii_map or {}
    if payload is None:
        txt = open(DATA_JS, encoding="utf-8").read()
        payload = json.loads(txt[len("window.DATA = "):].rstrip().rstrip(";"))

    R = sorted(payload["records"], key=lambda r: (r.get("f") or "", r.get("id") or ""), reverse=True)
    planes = payload.get("planes") or {}
    wb = openpyxl.Workbook()

    # ---------------- 1. RESUMEN
    ws = wb.active
    ws.title = "Resumen"
    ws.append(["VALIDACIÓN DE VENTAS - PENDIENTE DE VALIDACIÓN (SFUN)", "", ""])
    ws["A1"].font = Font(bold=True, size=14, color="1E3A5F")
    ws.append(["Actualizado:", payload.get("generado", ""), ""])
    ws.append([])

    tot = len(R)
    ok = sum(r["ok"] for r in R)
    no = tot - ok
    vn = [r for r in R if r["tipo"] == "Venta Nueva"]
    vn_ok = sum(r["ok"] for r in vn)
    ren = [r for r in R if r["tipo"] == "Renovacion"]
    ren_ok = sum(r["ok"] for r in ren)
    sin_f = sum(1 for r in R if r["firma"] not in FIRMA_OK)
    solo_f = sum(1 for r in R if r["mot"] and all(m["p"] == "Firma del cliente" for m in r["mot"]))
    d_neg = sum(-r["dif"] for r in R if r["dif"] < 0)
    d_pos = sum(r["dif"] for r in R if r["dif"] > 0)

    ws.append(["Indicador", "Cantidad / Valor", "%"])
    for c in ws[4]:
        c.fill = HDR_FILL
        c.font = HDR_FONT
    kpis = [
        ("Total contratos pendientes", tot, 1.0),
        ("CUMPLEN", ok, ok / max(tot, 1)),
        ("NO CUMPLEN", no, no / max(tot, 1)),
        ("Venta Nueva - Total", len(vn), len(vn) / max(tot, 1)),
        ("Venta Nueva - CUMPLEN", vn_ok, vn_ok / max(len(vn), 1)),
        ("Venta Nueva - NO CUMPLEN", len(vn) - vn_ok, (len(vn) - vn_ok) / max(len(vn), 1)),
        ("Renovación - Total", len(ren), len(ren) / max(tot, 1)),
        ("Renovación - CUMPLEN", ren_ok, ren_ok / max(len(ren), 1)),
        ("Sin firma válida del cliente", sin_f, sin_f / max(tot, 1)),
        ("No cumplen SOLO por falta de firma", solo_f, solo_f / max(no, 1)),
        ("Cobrado de menos (Venta Nueva, mensual)", d_neg, None),
        ("Cobrado de más (Venta Nueva, mensual)", d_pos, None),
    ]
    for lbl, val, p in kpis:
        ws.append([lbl, val, p])
        rr = ws.max_row
        if "Cobrado" in lbl:
            ws.cell(rr, 2).number_format = "$#,##0"
        else:
            ws.cell(rr, 2).number_format = "#,##0"
        if p is not None:
            ws.cell(rr, 3).number_format = "0.0%"

    ws.append([])
    r_pol = ws.max_row + 1
    ws.append(["Política de rechazo", "Contratos afectados", "% del total"])
    for c in ws[r_pol]:
        c.fill = HDR_FILL
        c.font = HDR_FONT
    pc = Counter()
    for r in R:
        for p in {m["p"] for m in r["mot"]}:
            pc[p] += 1
    for p, cnt in pc.most_common():
        ws.append([p, cnt, cnt / max(tot, 1)])
        ws.cell(ws.max_row, 2).number_format = "#,##0"
        ws.cell(ws.max_row, 3).number_format = "0.0%"

    ws.append([])
    r_fir = ws.max_row + 1
    ws.append(["Estado de firma del cliente", "Contratos", "% del total"])
    for c in ws[r_fir]:
        c.fill = HDR_FILL
        c.font = HDR_FONT
    fc = Counter(r["firma"] for r in R)
    for f, cnt in fc.most_common():
        ws.append([f, cnt, cnt / max(tot, 1)])
        ws.cell(ws.max_row, 2).number_format = "#,##0"
        ws.cell(ws.max_row, 3).number_format = "0.0%"

    auto_width(ws, 48)

    # ---------------- Helper detalle
    DET_HEADERS = [
        "Contrato", "Estado", "Políticas de rechazo", "Motivos", "Detalle (por qué no cumple)",
        "Firma del cliente", "Adjuntos (links)", "Fecha", "Días", "Antigüedad",
        "Titular / Contratante", "Cédula", "Teléfono", "Dirección",
        "Compañía", "Regional", "Sede", "Producto", "Parámetros del producto (SFUN)", "Vendedor", "Jefe inmediato", "Tipo de venta", "Canal",
        "Valor total (SFUN)", "Valor total esperado", "Diferencia liquidación", "Desglose esperado",
        "Beneficiarios", "Mascotas", "Servicios", "Link SFUN",
    ]

    def write_detail_sheet(title, rows):
        wsd = wb.create_sheet(title)
        wsd.append(DET_HEADERS)
        for r in rows:
            is_ok = bool(r["ok"])
            pols = "" if is_ok else " | ".join(sorted({m["p"] for m in r["mot"]}))
            mots = "Cumple" if is_ok else " | ".join(m["m"] for m in r["mot"])
            dets = "" if is_ok else " | ".join(m["d"] for m in r["mot"])
            adj_str = " | ".join(f"{a['t']}: {a['u']}" for a in (r.get("adj") or []))
            p_res = (planes.get(r["prod"]) or {}).get("resumen") or "—"
            pi = pii_map.get(r["id"]) or {}
            tit = pi.get("tit") or r.get("tit") or ""
            ced = pi.get("ced") or r.get("ced") or ""
            tel = pi.get("tel") or r.get("tel") or ""
            dir_ = pi.get("dir") or r.get("dir") or ""
            wsd.append([
                r["id"],
                "CUMPLE" if is_ok else "NO CUMPLE",
                pols, mots, dets,
                r["firma"], adj_str, r["f"], r["dias"], r["tramo"],
                tit, ced, tel, dir_,
                r["emp"], r["reg"], r["sede"], r["prod"], p_res, r["vend"], r.get("jefe", "Sin jefe asignado"), r["tipo"], r["canal"],
                r["valor"], r.get("val_esp", 0), r["dif"], r.get("desg", "—"),
                r["nb"], r["nm"], r["ns"], r["url"],
            ])
            rr = wsd.max_row
            c_id = wsd.cell(rr, 1)
            c_id.hyperlink = r["url"]
            c_id.font = LINK_FONT
            c_st = wsd.cell(rr, 2)
            c_st.fill = OK_FILL if is_ok else BAD_FILL
            c_st.font = OK_FONT if is_ok else BAD_FONT
            c_f = wsd.cell(rr, 6)
            if r["firma"] in FIRMA_OK:
                c_f.fill = OK_FILL
                c_f.font = OK_FONT
            elif r["firma"].startswith("SIN") or r["firma"] in ("Adjunto SIN firma del cliente", "Adjunto no es contrato"):
                c_f.fill = BAD_FILL
                c_f.font = BAD_FONT
            else:
                c_f.fill = WARN_FILL
                c_f.font = WARN_FONT
            wsd.cell(rr, 24).number_format = "$#,##0"
            wsd.cell(rr, 25).number_format = "$#,##0"
            wsd.cell(rr, 26).number_format = "$#,##0"
        style_header(wsd)
        widths = {
            "A": 15, "B": 13, "C": 28, "D": 40, "E": 55, "F": 30, "G": 45,
            "H": 12, "I": 8, "J": 14,
            "K": 30, "L": 15, "M": 15, "N": 38,
            "O": 24, "P": 20, "Q": 18, "R": 26, "S": 52,
            "T": 28, "U": 28, "V": 16, "W": 16, "X": 16, "Y": 18, "Z": 18, "AA": 40, "AB": 13, "AC": 11, "AD": 11, "AE": 42,
        }
        for k, v in widths.items():
            wsd.column_dimensions[k].width = v

    write_detail_sheet("NO CUMPLEN", [r for r in R if not r["ok"]])
    write_detail_sheet("Todos los contratos", R)

    # ---------------- Dimensiones
    def write_dim_sheet(title, key, label):
        wsx = wb.create_sheet(title)
        wsx.append([label, "Total", "Cumplen", "No cumplen", "% No cumple", "Sin firma", "Cobrado de menos", "Cobrado de más", "Motivo principal"])
        g = {}
        for r in R:
            k = r[key]
            o = g.setdefault(k, {"tot": 0, "ok": 0, "no": 0, "sinf": 0, "dneg": 0, "dpos": 0, "mot": Counter()})
            o["tot"] += 1
            if r["ok"]:
                o["ok"] += 1
            else:
                o["no"] += 1
            if r["firma"] not in FIRMA_OK:
                o["sinf"] += 1
            if r["dif"] < 0:
                o["dneg"] += -r["dif"]
            else:
                o["dpos"] += r["dif"]
            for m in {x["m"] for x in r["mot"]}:
                o["mot"][m] += 1
        for k, o in sorted(g.items(), key=lambda kv: (-kv[1]["no"], -kv[1]["tot"])):
            top = o["mot"].most_common(1)
            top_s = f"{top[0][0]} ({top[0][1]})" if top else "—"
            wsx.append([k, o["tot"], o["ok"], o["no"], o["no"] / max(o["tot"], 1), o["sinf"], o["dneg"], o["dpos"], top_s])
            rr = wsx.max_row
            wsx.cell(rr, 5).number_format = "0.0%"
            wsx.cell(rr, 7).number_format = "$#,##0"
            wsx.cell(rr, 8).number_format = "$#,##0"
        style_header(wsx)
        auto_width(wsx, 45)

    write_dim_sheet("Por Regional", "reg", "Regional")
    write_dim_sheet("Por Producto", "prod", "Producto")
    write_dim_sheet("Por Jefe inmediato", "jefe", "Jefe inmediato")
    write_dim_sheet("Por Vendedor", "vend", "Vendedor")

    # ---------------- Hojas anexas: TODOS los parametros de /app/plan (41 productos)
    if planes:
        prod_stats = defaultdict(lambda: [0, 0])  # [tot, ok]
        for r in R:
            prod_stats[r["prod"]][0] += 1
            if r["ok"]:
                prod_stats[r["prod"]][1] += 1

        wsp = wb.create_sheet("Param_Planes")
        wsp.append([
            "Producto (SFUN)", "Compañía", "Estado", "En Biblia JR", "Tipo de plan", "Tipo de contrato", "Modalidad",
            "Valor mensual base", "Cuota inscripción", "% Desc. máx", "Meses máx",
            "Afil. mín", "Afil. máx incl.", "Afil. totales", "Permite exceder", "Benef. repatriación",
            "Edad mín", "Edad máx", "Aplica parentesco", "Admite par. no conf.", "Valida cant. par.", "# Parentescos",
            "Mascotas incl.", "Edad máx masc. (años)", "Edad mín masc. (meses)", "Peso máx masc.", "Cant. masc. incl.", "% Desc. masc.", "Solo especies lista",
            "Incl. complementarios", "Req. seguro vida", "# Municipios", "# Canales", "# Excedentes", "# Restricciones", "# Servicios",
            "Pendientes", "Cumplen", "No cumplen", "% No cumple", "Resumen parámetros",
        ])
        for nm, p in sorted(planes.items()):
            tot_p, ok_p = prod_stats.get(nm, [0, 0])
            no_p = tot_p - ok_p
            wsp.append([
                nm, p["company"], "Inactivo" if p["deshabilitado"] else "Activo", "Sí" if p.get("en_biblia") else "No",
                p["tipo_plan"], p["tipo_contrato"], p["modalidad"],
                p["valor_mensual"], p["cuota_inscripcion"], p["porcentaje"], p["meses_maximo"],
                p["afiliados_min"], p["afiliados_max"], p["afiliados_totales"],
                "Sí" if p["permite_exceder"] else "No", p["benef_with_repatria"],
                p["edad_min"], p["edad_max"],
                "Sí" if p["aplicar_parentesco"] else "No", "Sí" if p["admitir_par_no_conf"] else "No",
                "Sí" if p["validar_cant_par"] else "No", len(p["parentescos"]),
                "Sí" if p["mascotas_incluidas"] else "No", p["edad_mascotas"], p["edad_min_mascota_meses"],
                p["peso_max_mascota"], p["cantidad_mascotas"], p["percent_discount_pet"],
                "Sí" if p["solo_especies_lista"] else "No",
                "Sí" if p["complementarios"] else "No", "Sí" if p["requiere_seguro_vida"] else "No",
                p["municipios"], len(p["canales"]), len(p["excedentes"]), len(p["restricciones"]), len(p["servicios"]),
                tot_p, ok_p, no_p, (no_p / tot_p) if tot_p else 0, p["resumen"],
            ])
            rr = wsp.max_row
            if p.get("url"):
                c1 = wsp.cell(rr, 1)
                c1.hyperlink = p["url"]
                c1.font = LINK_FONT
            c_est = wsp.cell(rr, 3)
            c_est.fill = BAD_FILL if p["deshabilitado"] else OK_FILL
            c_est.font = BAD_FONT if p["deshabilitado"] else OK_FONT
            wsp.cell(rr, 8).number_format = "$#,##0"
            wsp.cell(rr, 9).number_format = "$#,##0"
            wsp.cell(rr, 40).number_format = "0.0%"
        style_header(wsp)
        auto_width(wsp, 40)

        wse = wb.create_sheet("Param_Excedentes")
        wse.append(["Producto", "Compañía", "Estado", "Condición edad", "Edad / rango", "Valor excedente"])
        for nm, p in sorted(planes.items()):
            for e in p["excedentes"]:
                wse.append([nm, p["company"], "Inactivo" if p["deshabilitado"] else "Activo", e["op"], e["rango"], e["valor"]])
                wse.cell(wse.max_row, 6).number_format = "$#,##0"
        style_header(wse)
        auto_width(wse, 35)

        wsc = wb.create_sheet("Param_Canales")
        wsc.append(["Producto", "Compañía", "Estado", "Canal", "Exige cuota inicial"])
        for nm, p in sorted(planes.items()):
            for c in p["canales"]:
                wsc.append([nm, p["company"], "Inactivo" if p["deshabilitado"] else "Activo", c["canal"], "Sí" if c["ci"] else "No"])
        style_header(wsc)
        auto_width(wsc, 35)

        wsr = wb.create_sheet("Param_Restricciones")
        wsr.append(["Producto", "Compañía", "Tipo", "Cantidad / Especie", "Operador", "Edad / Valor"])
        for nm, p in sorted(planes.items()):
            for x in p["restricciones"]:
                wsr.append([nm, p["company"], "Restricción edad", x["cantidad"], x["op"], x["edad"]])
            for x in p["especies"]:
                wsr.append([nm, p["company"], "Especie mascota", x["especie"], "Valor", x["valor"]])
                wsr.cell(wsr.max_row, 6).number_format = "$#,##0"
        style_header(wsr)
        auto_width(wsr, 35)

        wss = wb.create_sheet("Param_Servicios")
        wss.append(["Producto", "Compañía", "Servicio adicional", "Valor", "Básico", "Automático (obligatorio)"])
        for nm, p in sorted(planes.items()):
            for x in p["servicios"]:
                wss.append([nm, p["company"], x["servicio"], x["valor"], "Sí" if x["basico"] else "No", "Sí" if x["auto"] else "No"])
                wss.cell(wss.max_row, 4).number_format = "$#,##0"
        style_header(wss)
        auto_width(wss, 40)

        wspar = wb.create_sheet("Param_Parentescos")
        wspar.append(["Producto", "Compañía", "Parentesco", "Cantidad permitida", "Edad mínima", "Edad máxima"])
        for nm, p in sorted(planes.items()):
            for x in p["parentescos"]:
                wspar.append([nm, p["company"], x["parentesco"], x["cantidad"], x["edad_min"], x["edad_max"]])
        style_header(wspar)
        auto_width(wspar, 35)

    try:
        wb.save(out_path)
        print(f"OK | {out_path} ({os.path.getsize(out_path)/1024:.1f} KB)")
    except PermissionError:
        import datetime
        alt = out_path.replace(".xlsx", f"_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
        wb.save(alt)
        print(f"OK (archivo principal abierto en Excel, guardado como copia) | {alt} ({os.path.getsize(alt)/1024:.1f} KB)")


if __name__ == "__main__":
    build_excel()
