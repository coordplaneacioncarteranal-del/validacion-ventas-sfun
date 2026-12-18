import json
import os
from collections import Counter, defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

BASE = os.path.dirname(os.path.abspath(__file__))
DATA_JS = os.path.join(BASE, "docs", "data.js")
OUT_XLSX = os.path.join(BASE, "Validacion_Ventas_Pendientes.xlsx")

FIRMA_OK = {"Firma digital OTP", "Firma digital (trazo)", "Firma física con soporte"}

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


def build_excel(payload=None, out_path=OUT_XLSX):
    if payload is None:
        txt = open(DATA_JS, encoding="utf-8").read()
        payload = json.loads(txt[len("window.DATA = "):].rstrip().rstrip(";"))

    R = sorted(payload["records"], key=lambda r: (r.get("f") or "", r.get("id") or ""), reverse=True)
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
        "Compañía", "Regional", "Sede", "Producto", "Vendedor", "Tipo de venta", "Canal",
        "Valor total", "Diferencia liquidación", "Beneficiarios", "Mascotas", "Servicios", "Link SFUN",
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
            wsd.append([
                r["id"],
                "CUMPLE" if is_ok else "NO CUMPLE",
                pols, mots, dets,
                r["firma"], adj_str, r["f"], r["dias"], r["tramo"],
                r["emp"], r["reg"], r["sede"], r["prod"], r["vend"], r["tipo"], r["canal"],
                r["valor"], r["dif"], r["nb"], r["nm"], r["ns"], r["url"],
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
            elif r["firma"].startswith("SIN"):
                c_f.fill = BAD_FILL
                c_f.font = BAD_FONT
            else:
                c_f.fill = WARN_FILL
                c_f.font = WARN_FONT
            wsd.cell(rr, 18).number_format = "$#,##0"
            wsd.cell(rr, 19).number_format = "$#,##0"
        style_header(wsd)
        widths = {
            "A": 15, "B": 13, "C": 28, "D": 40, "E": 55, "F": 30, "G": 45,
            "H": 12, "I": 8, "J": 14, "K": 24, "L": 20, "M": 18, "N": 26,
            "O": 28, "P": 16, "Q": 16, "R": 14, "S": 18, "T": 13, "U": 11, "V": 11, "W": 42,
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
    write_dim_sheet("Por Vendedor", "vend", "Vendedor")

    wb.save(out_path)
    print(f"OK | {out_path} ({os.path.getsize(out_path)/1024:.1f} KB)")


if __name__ == "__main__":
    build_excel()
