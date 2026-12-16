"""Genera docs/data.js cruzando los Funnel (ventas) con las Tabla_Detalle_Certif (facturación).

Uso:  python scripts/build_data.py <carpeta_excels> [<otra_carpeta> ...] [--out docs/data.js] [--excel cruce.xlsx] [--anonimo] [--regulado S48_FUNNEL_CUIDAS.xlsx]

El tipo de archivo (ventas o certificación) se detecta por sus columnas y el canal
(Inbound / Outbound) por la columna Canal, así que se pueden mezclar carpetas.

Clave de cruce: Funnel.Contrato  ==  Certif.'Línea Contrato'
"""
import glob, json, os, re, sys
from datetime import datetime
import pandas as pd

MESES = {"junio": 6, "julio": 7, "agosto": 8, "setiembre": 9, "septiembre": 9,
         "octubre": 10, "noviembre": 11, "diciembre": 12, "enero": 1, "febrero": 2,
         "marzo": 3, "abril": 4, "mayo": 5}
NO_COMISIONABLE = {"Producto no comisionable", "CUPS comisionado último año",
                   "SERVICIO COMISIONADO EN ÚLTIMO AÑO"}


def mes_de(path):
    name = os.path.basename(path).lower()
    for k, v in MESES.items():
        if k in name:
            return v
    raise ValueError(f"No encuentro el mes en el nombre: {path}")


def canal_de(valor):
    return "Outbound" if "OUTBOUND" in str(valor).upper() else "Inbound"


def txt(v):
    return v if isinstance(v, str) else ""


def leer(carpetas):
    fun, cer = [], []
    for carpeta in carpetas:
        for p in sorted(glob.glob(os.path.join(carpeta, "*.xlsx"))):
            df = pd.read_excel(p, header=2, dtype=str)
            df["_mes"] = mes_de(p)
            df["_canal"] = df["Canal"].map(canal_de)
            (cer if "Línea Contrato" in df.columns else fun).append(df)
    return pd.concat(fun, ignore_index=True), pd.concat(cer, ignore_index=True)


def clasificar(r):
    if r["Ind Certificada"] == "1":
        return "Pagada" if r["neto"] > 0 else "Pagada y revertida"
    if r["Ind Activada"] != "1":
        return "No activada"
    motivo = r["Rechazo Certificación"]
    if motivo in NO_COMISIONABLE:
        return "No comisionable"
    if motivo == "En periodo de certificación":
        return "Pendiente en plazo"
    return "Activa sin pago"


CORTE_DICIEMBRE = pd.Timestamp("2026-12-24")  # fin de lote de diciembre según el calendario; editable


def comparativa_meses(F, C):
    """Mes de facturación según el funnel (Fecha Certificado) frente al mes real en la factura."""
    com = C[C["Acción Certificación"] == "Comisión"]
    primera = com.groupby("Línea Contrato")["Mes Certificación"].min()
    F["mesFactFunnel"] = F["Fecha Certificado"].where(F["Ind Certificada"] == "1")
    F["mesFactFactura"] = F["Contrato"].map(primera)
    F["coincideMes"] = (F["mesFactFunnel"] == F["mesFactFactura"]) & F["mesFactFunnel"].notna()
    cert = F[F["mesFactFunnel"].notna()].copy()
    cert["lag"] = cert["mesFactFunnel"].str[4:6].astype(int) - cert["_mes"]
    funnel_set = set(F["Contrato"].dropna())
    filas = []
    for (canal, mes), g in C.groupby(["_canal", "Mes Certificación"]):
        m = int(mes[4:6])
        cf = cert[(cert["_canal"] == canal) & (cert["mesFactFunnel"] == mes)]
        altas = com[(com["_canal"] == canal) & (com["Mes Certificación"] == mes)]
        altas_nuevas = altas[altas["Línea Contrato"].map(primera) == mes]
        en_funnel = g["Línea Contrato"].isin(funnel_set)
        acc = g.groupby("Acción Certificación")["Importe"].sum()
        filas.append({
            "canal": canal, "mes": m,
            "funnelLineas": int(len(cf)),
            "facturaAltas": int(altas_nuevas["Línea Contrato"].nunique()),
            "coinciden": int(cf["coincideMes"].sum()),
            "comisionAltasFunnel": round(float(altas_nuevas[altas_nuevas["Línea Contrato"].isin(funnel_set)]["Importe"].sum()), 2),
            "comision": round(float(acc.get("Comisión", 0)), 2),
            "incentivo": round(float(acc.get("Incentivo", 0)), 2),
            "decomision": round(float(acc.get("Decomisión", 0) + acc.get("Penalización", 0)), 2),
            "otros": round(float(acc.get("Regularización", 0)), 2),
            "fueraFunnel": round(float(g.loc[~en_funnel, "Importe"].sum()), 2),
            "total": round(float(g["Importe"].sum()), 2),
        })
    lag = (cert.assign(lag=cert["lag"].clip(upper=3)).groupby(["_canal", "_mes", "lag"]).size()
           .reset_index(name="n").rename(columns={"_canal": "canal", "_mes": "mes"}))
    return filas, lag.to_dict("records")


def proyeccion_diciembre(F, C):
    """Estimación de lo que se facturará en diciembre, por canal."""
    hist = C.pivot_table(index=["_canal", "Mes Certificación"], columns="Acción Certificación", values="Importe",
                         aggfunc="sum", fill_value=0)
    com = C[(C["Acción Certificación"] == "Comisión") & C["Mes Certificación"].isin(sorted(C["Mes Certificación"].unique())[-3:])]
    precio = com.groupby(["_canal", "Linea Producto"])["Importe"].mean()
    precio_canal = com.groupby("_canal")["Importe"].mean()
    act = pd.to_datetime(F["Fecha Activación "], errors="coerce")
    hoy = pd.to_datetime(F["Creación Pedido"], errors="coerce").max().normalize()
    out = {"supuestos": {"corte": str(CORTE_DICIEMBRE.date()), "datosHasta": str(hoy.date())}, "canales": {}}
    for canal in sorted(F["_canal"].unique()):
        f = F[F["_canal"] == canal]
        a = act[f.index]
        pend = f[(f["estado"] == "Pendiente en plazo") & (a <= CORTE_DICIEMBRE)]
        p_of = lambda prod: float(precio.get((canal, prod), precio_canal.get(canal, 0)))
        pend_eur = float(sum(p_of(x) for x in pend["Línea Producto"]))
        # activaciones que faltan hasta el corte, al ritmo de lo que va de diciembre
        dic = f[(a >= "2026-12-01") & (a <= hoy)]
        dias = max(1, (hoy - pd.Timestamp("2026-12-01")).days + 1)
        restantes = max(0, (CORTE_DICIEMBRE - hoy).days)
        comisionables = dic[dic["estado"] != "No comisionable"]
        ritmo = len(comisionables) / dias
        extra_n = ritmo * restantes
        precio_medio = pend_eur / len(pend) if len(pend) else float(precio_canal.get(canal, 0))
        extra_eur = extra_n * precio_medio
        h = hist.loc[canal]
        inc_q = [float(h.loc[m, "Incentivo"]) for m in h.index if m[4:6] in ("03", "06", "09") and "Incentivo" in h.columns]
        ult3 = h.tail(3)
        dec = (ult3.get("Decomisión", 0) + ult3.get("Penalización", 0))
        base = pend_eur + extra_eur + (sum(inc_q) / len(inc_q) if inc_q else 0) + float(dec.mean())
        out["canales"][canal] = {
            "pendientes": int(len(pend)), "pendientesEur": round(pend_eur, 0),
            "extraLineas": round(extra_n, 0), "extraEur": round(extra_eur, 0), "ritmoDiario": round(ritmo, 1), "diasRestantes": int(restantes),
            "incentivo": round(sum(inc_q) / len(inc_q), 0) if inc_q else 0,
            "incentivoMin": round(min(inc_q), 0) if inc_q else 0, "incentivoMax": round(max(inc_q), 0) if inc_q else 0,
            "decomision": round(float(dec.mean()), 0), "decomisionMin": round(float(dec.min()), 0), "decomisionMax": round(float(dec.max()), 0),
            "total": round(base, 0),
            "bajo": round(pend_eur + (min(inc_q) if inc_q else 0) + float(dec.min()), 0),
            "alto": round(pend_eur + extra_eur + (max(inc_q) if inc_q else 0) + float(dec.max()), 0),
            "historico": [{"mes": int(m[4:6]), "neto": round(float(h.loc[m].sum()), 0)} for m in h.index],
        }
    return out


TARIFA_REGULADO = {"Recepción": 22, "Emisión": 33}  # € por venta GESTIONADA


def leer_regulado(path):
    """Funnel Regulado (Cuidas): hoja VT. Solo se leen columnas sin datos personales."""
    import warnings
    import openpyxl
    warnings.filterwarnings("ignore", category=UserWarning)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb["VT"]
    filas = ws.iter_rows(values_only=True)
    cab = list(next(filas))
    cols = ["ID_DOCOUT", "Fecha Grabación", "ESTADO", "Canal", "PRODUCTO_CUIDA", "Observaciones"]
    idx = [cab.index(c) for c in cols]
    datos, vacias = [], 0
    for r in filas:
        if r[idx[0]] is None and r[idx[1]] is None:
            vacias += 1
            if vacias > 200:
                break
            continue
        vacias = 0
        datos.append([r[i] for i in idx])
    R = pd.DataFrame(datos, columns=cols).drop_duplicates("ID_DOCOUT")
    R["fecha"] = pd.to_datetime(R["Fecha Grabación"], errors="coerce")
    R = R[R["fecha"].notna()]
    R["mes"] = R["fecha"].dt.month
    R["gestionada"] = R["ESTADO"].astype(str).str.upper().eq("GESTIONADA")
    R["importe"] = R["Canal"].map(TARIFA_REGULADO).fillna(0) * R["gestionada"]
    return R


def resumen_regulado(R):
    mensual = (R.groupby(["mes", "Canal", "ESTADO"]).agg(n=("ID_DOCOUT", "size"), importe=("importe", "sum"))
               .reset_index().rename(columns={"Canal": "canal", "ESTADO": "estado"}))
    prod = (R[R["gestionada"]].groupby(["Canal", "PRODUCTO_CUIDA"]).agg(n=("ID_DOCOUT", "size"), importe=("importe", "sum"))
            .reset_index().rename(columns={"Canal": "canal", "PRODUCTO_CUIDA": "producto"}))
    motivos = (R[~R["gestionada"]].assign(m=R["Observaciones"].fillna(R["ESTADO"]))
               .groupby("m").size().sort_values(ascending=False).head(8))
    hasta = R["fecha"].max()
    fin = hasta + pd.offsets.MonthEnd(0)
    ult = R[R["mes"] == hasta.month]
    dias = hasta.day
    falta = (fin - hasta).days
    proy = {}
    for canal, tarifa in TARIFA_REGULADO.items():
        g = int((ult["gestionada"] & (ult["Canal"] == canal)).sum())
        ritmo = g / dias if dias else 0
        proy[canal] = {"hastaHoy": g, "importeHoy": g * tarifa, "ritmo": round(ritmo, 1),
                       "estimadas": round(g + ritmo * falta), "importe": round((g + ritmo * falta) * tarifa)}
    return {
        "tarifas": TARIFA_REGULADO, "datosHasta": str(hasta.date()), "mesActual": int(hasta.month), "diasRestantes": int(falta),
        "mensual": mensual.to_dict("records"), "productos": prod.to_dict("records"),
        "motivos": [{"motivo": k, "n": int(v)} for k, v in motivos.items()], "proyeccion": proy,
    }


MESES_NOMBRE = {1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril", 5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
                9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre"}


def escribir_cruce(F, C, path, comp=None, proy=None, reg=None):
    """Excel con cada línea de venta y lo que trae la facturación para su contrato."""
    piv = C.pivot_table(index="Línea Contrato", columns="Acción Certificación", values="Importe", aggfunc="sum", fill_value=0)
    piv = piv.reindex(columns=["Comisión", "Incentivo", "Decomisión", "Penalización"], fill_value=0)
    piv.columns = ["Fact. Comisión", "Fact. Incentivo", "Fact. Decomisión", "Fact. Penalización"]
    extra = C.groupby("Línea Contrato").agg(**{
        "Fact. Meses certificación": ("Mes Certificación", lambda s: ", ".join(sorted(set(s)))),
        "Fact. Periodos": ("Periodo Certificación", lambda s: ", ".join(sorted(set(s.dropna())))),
        "Fact. Primera compensación": ("Fecha Compensación", "min"),
        "Fact. Última compensación": ("Fecha Compensación", "max"),
        "Fact. Acciones": ("Acción Certificación Extendida", lambda s: ", ".join(sorted(set(s.dropna())))),
        "Fact. Fecha baja": ("Fecha Baja", "max"),
        "Fact. Nº movimientos": ("Importe", "size"),
    })
    fac = piv.join(extra)
    X = F.merge(fac, left_on="Contrato", right_index=True, how="left")
    pagado = {"Pagada": "Sí", "Pagada y revertida": "Sí, pero revertido", "Activa sin pago": "No",
              "Pendiente en plazo": "No, pendiente en plazo", "No comisionable": "No aplica (no comisiona)",
              "No activada": "No aplica (no activada)"}
    X["¿Pagado?"] = X["estado"].map(pagado)
    X["Estado cobro"] = X["estado"]
    X["Canal"] = X["_canal"]
    X["Mes venta"] = X["_mes"].map(MESES_NOMBRE)
    X["Fact. Neto"] = X["neto"]
    X["Mes facturación (funnel)"] = X["mesFactFunnel"]
    X["Mes 1ª facturación (factura)"] = X["mesFactFactura"]
    X["¿Coincide mes?"] = X["coincideMes"].map({True: "Sí", False: "No"}).where(X["mesFactFunnel"].notna() | X["mesFactFactura"].notna(), "")
    X["Meses venta → factura"] = pd.to_numeric(X["mesFactFactura"].str[4:6], errors="coerce") - X["_mes"]
    X["En facturación"] = X["enFacturacion"].map({True: "Sí", False: "No"})
    X["Pedido"] = X["Pedido"].fillna("").str.split(".").str[0]
    for c in ["Creación Pedido", "Fecha Activación ", "Baja Contrato", "Fact. Primera compensación", "Fact. Última compensación", "Fact. Fecha baja"]:
        X[c] = pd.to_datetime(X[c], errors="coerce").dt.date
    cols = ["Canal", "Mes venta", "Contrato", "Pedido", "Línea Producto", "Producto", "Estado Pedido", "Estado Línea Pedido",
            "Creación Pedido", "Fecha Activación ", "Baja Contrato", "Agente", "Usuario Grabador", "Tipo Contrato",
            "Ind Activada", "Ind Certificada", "Rechazo Certificación", "¿Pagado?", "Estado cobro", "En facturación",
            "Fact. Comisión", "Fact. Incentivo", "Fact. Decomisión", "Fact. Penalización", "Fact. Neto",
            "Fact. Meses certificación", "Fact. Periodos", "Fact. Primera compensación", "Fact. Última compensación",
            "Fact. Acciones", "Fact. Fecha baja", "Fact. Nº movimientos",
            "Mes facturación (funnel)", "Mes 1ª facturación (factura)", "¿Coincide mes?", "Meses venta → factura"]
    X = X.sort_values(["Canal", "_mes", "Contrato"])[cols + ["_mes"]].rename(columns={"Fecha Activación ": "Fecha Activación"})
    resumen = (X.assign(n=1).pivot_table(index=["Canal", "_mes", "Mes venta"], columns="¿Pagado?", values="n", aggfunc="sum", fill_value=0)
               .reset_index().drop(columns="_mes"))
    netos = X.groupby(["Canal", "_mes"])["Fact. Neto"].sum().values
    orden = ["Canal", "Mes venta", "Sí", "Sí, pero revertido", "No", "No, pendiente en plazo",
             "No aplica (no comisiona)", "No aplica (no activada)"]
    resumen = resumen.reindex(columns=orden, fill_value=0)
    resumen["Neto facturado"] = netos.round(2)
    X = X.drop(columns="_mes")
    no_pag = X[X["¿Pagado?"].isin(["No", "No, pendiente en plazo"])]

    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        resumen.to_excel(xw, sheet_name="Resumen", index=False)
        no_pag.to_excel(xw, sheet_name="No pagadas", index=False)
        X.to_excel(xw, sheet_name="Cruce", index=False)
        if comp:
            cdf = pd.DataFrame(comp).sort_values(["canal", "mes"])
            cdf["mes"] = cdf["mes"].map(MESES_NOMBRE)
            cdf.columns = ["Canal", "Mes facturación", "Líneas con ese mes en funnel", "Altas nuevas en factura",
                           "Coinciden", "Comisión de altas del funnel", "Comisión total", "Incentivo",
                           "Decomisión y penalización", "Regularización", "De ventas fuera del funnel", "Total facturado"]
            cdf.to_excel(xw, sheet_name="Funnel vs Factura", index=False)
        if reg:
            m = pd.DataFrame(reg["mensual"]).pivot_table(index="mes", columns=["canal", "estado"], values="n", aggfunc="sum", fill_value=0)
            m.columns = [f"{c} · {e}" for c, e in m.columns]
            imp = pd.DataFrame(reg["mensual"]).groupby("mes")["importe"].sum()
            m["Importe gestionadas €"] = imp
            m.index = m.index.map(MESES_NOMBRE)
            m.reset_index().rename(columns={"mes": "Mes grabación"}).to_excel(xw, sheet_name="Regulado", index=False)
        if proy:
            filas = []
            for canal, p in proy["canales"].items():
                filas += [[canal, "Ventas ya activadas pendientes de certificar", p["pendientes"], p["pendientesEur"]],
                          [canal, f"Activaciones estimadas hasta el corte ({p['diasRestantes']} días a {p['ritmoDiario']}/día)", p["extraLineas"], p["extraEur"]],
                          [canal, "Incentivo trimestral (media mar/jun/sep)", None, p["incentivo"]],
                          [canal, "Decomisiones y penalizaciones (media 3 meses)", None, p["decomision"]],
                          [canal, "TOTAL estimado diciembre", None, p["total"]],
                          [canal, "Rango (bajo – alto)", None, f"{p['bajo']:.0f} – {p['alto']:.0f}"]]
            pd.DataFrame(filas, columns=["Canal", "Concepto", "Líneas", "Importe €"]).to_excel(xw, sheet_name="Proyección diciembre", index=False)
        for ws in xw.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for i, cell in enumerate(ws[1], 1):
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="0B4F8A" if str(cell.value).startswith("Fact.") else "10131A")
                ws.column_dimensions[get_column_letter(i)].width = max(10, min(32, len(str(cell.value)) + 4))
    print("Excel cruce:", path, len(X), "líneas")


def main():
    args = sys.argv[1:]
    salida = os.path.join(os.path.dirname(__file__), "..", "docs", "data.js")
    if "--out" in args:
        i = args.index("--out")
        salida = args[i + 1]
        args = args[:i] + args[i + 2:]
    anonimo = "--anonimo" in args
    args = [a for a in args if a != "--anonimo"]
    regulado = None
    if "--regulado" in args:
        i = args.index("--regulado")
        regulado = args[i + 1]
        args = args[:i] + args[i + 2:]
    excel = None
    if "--excel" in args:
        i = args.index("--excel")
        excel = args[i + 1]
        args = args[:i] + args[i + 2:]
    F, C = leer(args)
    C["Importe"] = C["Importe"].astype(float)
    C["pos"] = C["Importe"].where(C["Importe"] > 0, 0)
    C["neg"] = C["Importe"].where(C["Importe"] < 0, 0)
    cs = C.groupby("Línea Contrato").agg(abonado=("pos", "sum"), revertido=("neg", "sum"), neto=("Importe", "sum"),
                                         mesesCert=("Mes Certificación", lambda s: ",".join(sorted(set(s)))))
    F = F.merge(cs, left_on="Contrato", right_index=True, how="left")
    for c in ["abonado", "revertido", "neto"]:
        F[c] = F[c].fillna(0)
    F["Importe Total"] = pd.to_numeric(F["Importe Total"], errors="coerce").fillna(0)
    F["estado"] = F.apply(clasificar, axis=1)
    F["enFacturacion"] = F["Contrato"].isin(cs.index)

    # Control de consistencia: lo que dice el funnel vs lo que dice la facturación
    certF = F[F["Ind Certificada"] == "1"]
    inconsist = {
        "certificadasSinFactura": int((~certF["enFacturacion"]).sum()),
        "facturadasNoCertificadas": int((F["enFacturacion"] & (F["Ind Certificada"] != "1")).sum()),
        "importeDistinto": int(((certF["Importe Total"] - certF["neto"]).abs() > 0.01).sum()),
    }

    agg = (F.groupby(["_canal", "_mes", "Línea Producto", "estado"], dropna=False)
             .agg(n=("Pedido", "size"), abonado=("abonado", "sum"), revertido=("revertido", "sum"), neto=("neto", "sum"))
             .reset_index().rename(columns={"_canal": "canal", "_mes": "mes", "Línea Producto": "prod"}))
    agg["prod"] = agg["prod"].fillna("SIN DATO")

    det = F[F["estado"].isin(["Activa sin pago", "Pendiente en plazo", "No comisionable", "Pagada y revertida"]) |
            (F["revertido"] < 0)].copy()
    hoy = pd.Timestamp(datetime.now().date())
    act = pd.to_datetime(det["Fecha Activación "], errors="coerce")
    det["dias"] = (hoy - act).dt.days
    detalle = [
        [int(r["_mes"]), txt(r["Contrato"]), txt(r["Pedido"]).split(".")[0], txt(r["Línea Producto"]), txt(r["Producto"]),
         txt(r["Estado Línea Pedido"]), txt(r["Fecha Activación "])[:10], None if pd.isna(r["dias"]) else int(r["dias"]),
         r["estado"], txt(r["Rechazo Certificación"]), round(r["abonado"], 2), round(r["revertido"], 2), round(r["neto"], 2),
         txt(r["mesesCert"]), txt(r["Agente"]), r["_canal"]]
        for _, r in det.sort_values(["_mes", "Contrato"]).iterrows()
    ]

    if anonimo:  # versión publicable: sin contrato, pedido ni agente
        for r in detalle:
            r[1] = r[2] = r[14] = ""
    previas = C[~C["Línea Contrato"].isin(F["Contrato"])]
    prev = (previas.groupby(["_canal", "_mes"]).agg(n=("Línea Contrato", "nunique"), neto=("Importe", "sum")).reset_index()
            .rename(columns={"_canal": "canal", "_mes": "mes"}))

    fac = (C.groupby(["_canal", "_mes", "Acción Certificación"])["Importe"].sum().unstack(fill_value=0).reset_index()
             .rename(columns={"_canal": "canal", "_mes": "mes"}))

    comp, lag = comparativa_meses(F, C)
    proy = proyeccion_diciembre(F, C)

    reg = resumen_regulado(leer_regulado(regulado)) if regulado else None

    data = {
        "regulado": reg,
        "comparativa": comp,
        "lag": lag,
        "proyeccion": proy,
        "generado": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "mesesFunnel": sorted(int(m) for m in F["_mes"].unique()),
        "mesesFacturacion": sorted(int(m) for m in C["_mes"].unique()),
        "canales": sorted(F["_canal"].unique()),
        "mesesFacturacionCanal": {c: sorted(int(m) for m in g.unique()) for c, g in C.groupby("_canal")["_mes"]},
        "agg": agg.round(2).to_dict("records"),
        "detalleCols": ["mesVenta", "contrato", "pedido", "linea", "producto", "estadoLinea", "fechaActivacion", "dias",
                        "estado", "motivo", "abonado", "revertido", "neto", "mesesCert", "agente", "canal"],
        "detalle": detalle,
        "previas": prev.round(2).to_dict("records"),
        "facturacionPorMes": fac.round(2).to_dict("records"),
        "control": inconsist,
    }
    with open(salida, "w", encoding="utf-8") as fh:
        fh.write("window.DATA = ")
        json.dump(data, fh, ensure_ascii=False, separators=(",", ":"))
        fh.write(";\n")
    print("OK", salida, len(F), "líneas funnel,", len(C), "líneas facturación,", len(detalle), "en detalle")
    print("Estados:", F["estado"].value_counts().to_dict())
    print("Control:", inconsist)
    print("Proyección diciembre:", {k: v["total"] for k, v in proy["canales"].items()})
    if excel:
        escribir_cruce(F, C, excel, comp, proy, reg)
    print("Por canal:", F.groupby("_canal")["estado"].value_counts().to_dict())


if __name__ == "__main__":
    main()
