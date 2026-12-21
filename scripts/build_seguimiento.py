"""Seguimiento de activación de ventas para el back office (BO).

Clasifica cada línea de venta del funnel según en qué punto de la activación está:

  Activa          la línea está activa (Estado Línea Pedido = Activo)
  En activación   en curso (Pendiente, Solicitud enviada/aceptada, Documentación recibida) y con
                  menos de DIAS_PLAZO días desde la venta
  A recuperar     la venta se puede rescatar: lleva más de DIAS_PLAZO días en activación, la
                  solicitud fue rechazada, o el pedido quedó Fallido, Firmado-pendiente, en Borrador
                  o con Scoring aprobado sin grabar
  Anulada         la línea se anuló o tuvo Rechazo definitivo antes de activarse
  Cancelada       el pedido se canceló antes de grabarse (Cancelado, Scoring rechazado,
                  Fallido sin recuperación)
  Inactiva        se activó y después se dio de baja (Estado Línea Pedido = Inactivo)

Uso:
  python scripts/build_seguimiento.py <carpeta_excels> [<otra> ...]   # Excel originales del funnel
  python scripts/build_seguimiento.py Cruce_Funnel_Facturacion_2026.xlsx   # o el Excel de cruce ya generado
  opciones: [--out docs/seguimiento.js] [--excel Seguimiento_BO.xlsx] [--anonimo]
"""
import json, os, sys
from datetime import datetime
import pandas as pd

DIAS_PLAZO = 30  # días desde la venta a partir de los que una venta en activación pasa a «A recuperar»

DIAS_BAJA_DETALLE = 90  # en la web solo se listan las inactivas dadas de baja en los últimos 90 días (el Excel las trae todas)

ESTADOS = ["Activa", "En activación", "A recuperar", "Anulada", "Cancelada", "Inactiva"]
EN_CURSO = {"Pendiente", "Solicitud enviada", "Solicitud aceptada", "Documentación recibida"}
PEDIDO_RECUPERABLE = {"Fallido", "Firmado-pendiente", "Borrador", "Scoring aprobado"}
MESES_NOMBRE = {1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril", 5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
                9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre"}
NUM_MES = {v: k for k, v in MESES_NOMBRE.items()}
TRAMOS = [(-1, 15, "0-15 días"), (15, 30, "16-30 días"), (30, 60, "31-60 días"), (60, 90, "61-90 días"),
          (90, 180, "91-180 días"), (180, 10_000, "Más de 180 días")]


def txt(v):
    return "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v)


def cargar(args):
    """Devuelve un DataFrame con columnas normalizadas a partir de carpetas o del Excel de cruce."""
    if len(args) == 1 and args[0].lower().endswith(".xlsx"):
        X = pd.read_excel(args[0], sheet_name="Cruce", dtype=str)
        X["mes"] = X["Mes venta"].map(NUM_MES)
        return X
    sys.path.insert(0, os.path.dirname(__file__))
    from build_data import leer
    F, _ = leer(args)
    return F.rename(columns={"_canal": "Canal", "Fecha Activación ": "Fecha Activación", "_mes": "mes"})


def clasificar(df):
    linea = df["Estado Línea Pedido"].fillna("")
    pedido = df["Estado Pedido"].fillna("")
    dias = df["dias"]
    est = pd.Series("Cancelada", index=df.index)
    mot = pedido.where(pedido != "", "Sin estado de pedido")
    est[linea == "Activo"] = "Activa"
    est[linea == "Inactivo"] = "Inactiva"
    est[linea.isin(["Anulado", "Rechazo definitivo"])] = "Anulada"
    mot[linea.isin(["Activo", "Inactivo", "Anulado", "Rechazo definitivo"])] = linea
    curso = linea.isin(EN_CURSO)
    est[curso & (dias <= DIAS_PLAZO)] = "En activación"
    est[curso & (dias > DIAS_PLAZO)] = "A recuperar"
    mot[curso] = linea[curso] + " (" + pedido[curso] + ")"
    mot[curso & (dias > DIAS_PLAZO)] = f"Más de {DIAS_PLAZO} días en activación: " + linea[curso]
    rech = linea == "Solicitud rechazada"
    est[rech] = "A recuperar"
    mot[rech] = "Solicitud rechazada"
    rec = (linea == "Por grabar en transaccional") & pedido.isin(PEDIDO_RECUPERABLE)
    est[rec] = "A recuperar"
    mot[rec] = "Pedido " + pedido[rec] + " sin grabar"
    return est, mot


def tramo(d):
    if pd.isna(d):
        return "Sin fecha"
    for a, b, t in TRAMOS:
        if a < d <= b:
            return t
    return "Sin fecha"


def construir(X):
    X = X.copy()
    X["creacion"] = pd.to_datetime(X["Creación Pedido"], errors="coerce")
    ref = X["creacion"].max().normalize()
    X["dias"] = (ref - X["creacion"]).dt.days
    X["estadoBO"], X["motivoBO"] = clasificar(X)
    X["tramo"] = X["dias"].map(tramo)
    X["Línea Producto"] = X["Línea Producto"].fillna("SIN DATO")
    return X, ref


def resumen(X, ref, anonimo):
    agg = (X.groupby(["Canal", "mes", "Línea Producto", "estadoBO"]).size().reset_index(name="n")
           .rename(columns={"Canal": "canal", "Línea Producto": "prod", "estadoBO": "estado"}))
    mot = (X[X["estadoBO"] != "Activa"].groupby(["Canal", "estadoBO", "motivoBO"]).size().reset_index(name="n")
           .rename(columns={"Canal": "canal", "estadoBO": "estado", "motivoBO": "motivo"}))
    pend = X[X["estadoBO"].isin(["En activación", "A recuperar"])]
    tr = (pend.groupby(["Canal", "estadoBO", "tramo"]).size().reset_index(name="n")
          .rename(columns={"Canal": "canal", "estadoBO": "estado"}))
    baja = pd.to_datetime(X["Baja Contrato"], errors="coerce")
    inactiva_reciente = (X["estadoBO"] == "Inactiva") & ((ref - baja).dt.days <= DIAS_BAJA_DETALLE)
    det = X[X["estadoBO"].isin(["En activación", "A recuperar", "Anulada"]) | inactiva_reciente].sort_values(["dias"])
    cols = ["Canal", "mes", "Contrato", "Pedido", "Línea Producto", "Producto", "Tipo Contrato", "Estado Pedido",
            "Estado Línea Pedido", "Creación Pedido", "Fecha Activación", "Baja Contrato", "dias", "estadoBO",
            "motivoBO", "Agente"]
    filas = []
    for r in det[cols].itertuples(index=False):
        r = list(r)
        f = [txt(r[0]), int(r[1]), txt(r[2]), txt(r[3]).split(".")[0], txt(r[4]), txt(r[5]), txt(r[6]), txt(r[7]),
             txt(r[8]), txt(r[9])[:10], txt(r[10])[:10], txt(r[11])[:10], None if pd.isna(r[12]) else int(r[12]),
             r[13], r[14], txt(r[15])]
        if anonimo:
            f[2] = f[3] = f[15] = ""
        filas.append(f)
    return {
        "generado": datetime.now().strftime("%Y-%m-%d %H:%M"), "datosHasta": str(ref.date()), "diasPlazo": DIAS_PLAZO, "diasBaja": DIAS_BAJA_DETALLE,
        "estados": ESTADOS, "canales": sorted(X["Canal"].unique()), "meses": sorted(int(m) for m in X["mes"].unique()),
        "agg": agg.to_dict("records"), "motivos": mot.to_dict("records"), "tramos": tr.to_dict("records"),
        "tramosOrden": [t for _, _, t in TRAMOS],
        "detalleCols": ["canal", "mes", "contrato", "pedido", "linea", "producto", "tipo", "estadoPedido", "estadoLinea",
                        "creacion", "activacion", "baja", "dias", "estado", "motivo", "agente"],
        "detalle": filas,
    }


def excel(X, ref, path):
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    X = X.sort_values(["Canal", "mes", "dias"]).copy()
    X["Mes venta"] = X["mes"].map(MESES_NOMBRE)
    X = X.rename(columns={"estadoBO": "Estado BO", "motivoBO": "Motivo", "dias": "Días desde la venta",
                          "tramo": "Antigüedad"})
    for c in ["Creación Pedido", "Fecha Activación", "Baja Contrato"]:
        X[c] = pd.to_datetime(X[c], errors="coerce").dt.date
    X["Pedido"] = X["Pedido"].fillna("").str.split(".").str[0]
    cols = ["Canal", "Mes venta", "Estado BO", "Motivo", "Días desde la venta", "Antigüedad", "Contrato", "Pedido",
            "Línea Producto", "Producto", "Tipo Contrato", "Estado Pedido", "Estado Línea Pedido", "Creación Pedido",
            "Fecha Activación", "Baja Contrato", "Agente", "Usuario Grabador"]
    if "Estado cobro" in X.columns:
        cols.append("Estado cobro")
    cols = [c for c in cols if c in X.columns]
    res = X.pivot_table(index=["Canal", "mes", "Mes venta"], columns="Estado BO", values="Contrato", aggfunc="size",
                        fill_value=0).reset_index().drop(columns="mes")
    res = res.reindex(columns=["Canal", "Mes venta"] + ESTADOS, fill_value=0)
    res["Total ventas"] = res[ESTADOS].sum(axis=1)
    res["% activación"] = (res["Activa"] / res["Total ventas"]).round(3)
    tot = res.groupby("Canal")[ESTADOS + ["Total ventas"]].sum().reset_index()
    tot["Mes venta"] = "TOTAL"
    tot["% activación"] = (tot["Activa"] / tot["Total ventas"]).round(3)
    res = pd.concat([res, tot[res.columns]], ignore_index=True)
    mot = (X[X["Estado BO"] != "Activa"].groupby(["Canal", "Estado BO", "Motivo"]).size()
           .reset_index(name="Líneas").sort_values(["Canal", "Estado BO", "Líneas"], ascending=[True, True, False]))
    hojas = [("A recuperar", "A recuperar"), ("En activación", "En activación"), ("Anuladas", "Anulada"),
             ("Canceladas", "Cancelada"), ("Inactivas", "Inactiva")]
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        res.to_excel(xw, sheet_name="Resumen", index=False)
        mot.to_excel(xw, sheet_name="Motivos", index=False)
        for hoja, est in hojas:
            sub = X[X["Estado BO"] == est][cols]
            if est in ("A recuperar", "En activación"):
                sub = sub.sort_values("Días desde la venta", ascending=False)
            sub.to_excel(xw, sheet_name=hoja, index=False)
        for ws in xw.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for i, cell in enumerate(ws[1], 1):
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="10131A")
                ws.column_dimensions[get_column_letter(i)].width = max(10, min(40, len(str(cell.value)) + 4))
        ws = xw.book["Resumen"]
        col = [c.value for c in ws[1]].index("% activación") + 1
        for row in ws.iter_rows(min_row=2, min_col=col, max_col=col):
            row[0].number_format = "0.0%"
    print("Excel BO:", path)


def main():
    args = sys.argv[1:]
    salida = os.path.join(os.path.dirname(__file__), "..", "docs", "seguimiento.js")
    xl = None
    if "--out" in args:
        i = args.index("--out"); salida = args[i + 1]; args = args[:i] + args[i + 2:]
    if "--excel" in args:
        i = args.index("--excel"); xl = args[i + 1]; args = args[:i] + args[i + 2:]
    anonimo = "--anonimo" in args
    args = [a for a in args if a != "--anonimo"]
    X, ref = construir(cargar(args))
    data = resumen(X, ref, anonimo)
    with open(salida, "w", encoding="utf-8") as fh:
        fh.write("window.SEG = ")
        json.dump(data, fh, ensure_ascii=False, separators=(",", ":"))
        fh.write(";\n")
    print("OK", salida, len(X), "líneas,", len(data["detalle"]), "en detalle. Datos hasta", ref.date())
    print(X.groupby("Canal")["estadoBO"].value_counts().unstack(fill_value=0)[ESTADOS].to_string())
    if xl:
        excel(X, ref, xl)


if __name__ == "__main__":
    main()
