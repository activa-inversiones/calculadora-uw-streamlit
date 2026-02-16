# app.py - CALCULADORA Uw v6.0 INTERACTIVA
# Ejecutar: streamlit run app.py
# Instalar: pip install streamlit numpy matplotlib openpyxl

import streamlit as st
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle
from matplotlib.gridspec import GridSpec
import math
import io
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import tempfile
import os


# ================================================================
# 1. BASE DE DATOS
# ================================================================

class DB:
    NCH = {
        "Zona 1": {"max": 3.6, "ref": "Arica, Iquique"},
        "Zona 2": {"max": 3.6, "ref": "Calama, Antofagasta"},
        "Zona 3": {"max": 3.6, "ref": "La Serena, Valparaiso"},
        "Zona 4": {"max": 3.0, "ref": "Santiago, Rancagua"},
        "Zona 5": {"max": 3.0, "ref": "Concepcion, Chillan"},
        "Zona 6": {"max": 2.4, "ref": "Temuco, Valdivia"},
        "Zona 7": {"max": 2.4, "ref": "Pto Montt, Chiloe"},
        "Zona 8": {"max": 2.1, "ref": "Coyhaique"},
        "Zona 9": {"max": 1.7, "ref": "Punta Arenas"},
    }

    PVC = {
        "58mm 3cam": {"Uf": 1.50, "cam": 3, "prof": 58},
        "60mm 3cam": {"Uf": 1.30, "cam": 3, "prof": 60},
        "65mm 4cam": {"Uf": 1.20, "cam": 4, "prof": 65},
        "70mm 5cam": {"Uf": 1.10, "cam": 5, "prof": 70},
        "76mm 5cam": {"Uf": 1.00, "cam": 5, "prof": 76},
        "80mm 6cam": {"Uf": 0.95, "cam": 6, "prof": 80},
        "85mm 7cam": {"Uf": 0.85, "cam": 7, "prof": 85},
    }

    ACERO = {
        "Sin refuerzo":  {"delta": 0.00, "espesor": 0.0},
        "Acero 1.0mm":   {"delta": 0.10, "espesor": 1.0},
        "Acero 1.2mm":   {"delta": 0.15, "espesor": 1.2},
        "Acero 1.5mm":   {"delta": 0.20, "espesor": 1.5},
        "Acero 2.0mm":   {"delta": 0.30, "espesor": 2.0},
        "Acero 2.5mm":   {"delta": 0.40, "espesor": 2.5},
        "Acero RPT":     {"delta": 0.10, "espesor": 1.5},
        "Fibra vidrio":  {"delta": 0.05, "espesor": 0.0},
    }

    APERTURA = {
        "Fijo":           {"f": 1.00, "ml": 0.050, "ms": 0.050, "mi": 0.050, "mt": 0.000, "burl": 0},
        "Abatible":       {"f": 1.00, "ml": 0.065, "ms": 0.065, "mi": 0.065, "mt": 0.035, "burl": 2},
        "Oscilobatiente": {"f": 1.00, "ml": 0.070, "ms": 0.070, "mi": 0.070, "mt": 0.040, "burl": 2},
        "Proyectante":    {"f": 1.05, "ml": 0.065, "ms": 0.070, "mi": 0.065, "mt": 0.035, "burl": 2},
        "Corredera":      {"f": 1.15, "ml": 0.080, "ms": 0.065, "mi": 0.090, "mt": 0.025, "burl": 0},
        "Elevadora":      {"f": 1.10, "ml": 0.085, "ms": 0.070, "mi": 0.095, "mt": 0.030, "burl": 1},
    }

    UG = {
        "Monolitico 4mm":                 5.8,
        "Monolitico 6mm":                 5.7,
        "DVH 4-12-4 aire":                2.8,
        "DVH 4-16-4 aire":                2.7,
        "DVH 4-16-4 argon":               2.4,
        "DVH Low-E 4-12-4 aire":          1.7,
        "DVH Low-E 4-16-4 aire":          1.5,
        "DVH Low-E 4-12-4 argon":         1.3,
        "DVH Low-E 4-16-4 argon":         1.1,
        "DVH Low-E 0.05 4-16-4 argon":    1.0,
        "TVH Low-E 4-12-4-12-4 argon":    0.7,
        "TVH Low-E 4-16-4-16-4 argon":    0.6,
    }

    PSI = {
        "Aluminio":           {"DVH": 0.10, "LowE": 0.11, "TVH": 0.10},
        "Acero galvanizado":  {"DVH": 0.09, "LowE": 0.10, "TVH": 0.09},
        "Acero inoxidable":   {"DVH": 0.06, "LowE": 0.07, "TVH": 0.06},
        "Warm-edge plastico": {"DVH": 0.04, "LowE": 0.05, "TVH": 0.04},
        "Warm-edge hibrido":  {"DVH": 0.04, "LowE": 0.04, "TVH": 0.03},
        "Super warm-edge":    {"DVH": 0.03, "LowE": 0.03, "TVH": 0.03},
        "TPS flexible":       {"DVH": 0.03, "LowE": 0.03, "TVH": 0.02},
    }

    Rsi = 0.13
    Rse = 0.04

    @staticmethod
    def Uf_pvc(serie, acero, apertura):
        base = DB.PVC.get(serie, {"Uf": 1.30})["Uf"]
        delta = DB.ACERO.get(acero, {"delta": 0.0})["delta"]
        factor = DB.APERTURA.get(apertura, {"f": 1.0})["f"]
        return round((base + delta) * factor, 2)

    @staticmethod
    def marcos(apertura):
        d = DB.APERTURA.get(apertura, DB.APERTURA["Abatible"])
        return d["ml"], d["ms"], d["mi"], d["mt"]

    @staticmethod
    def info_perfil(serie, acero, apertura):
        p = DB.PVC.get(serie, {"cam": 3, "prof": 60})
        a = DB.ACERO.get(acero, {"espesor": 0})
        ap = DB.APERTURA.get(apertura, {"burl": 0})
        return {
            "camaras": p["cam"],
            "prof_mm": p["prof"],
            "acero_mm": a["espesor"],
            "burletes": ap["burl"],
        }


# ================================================================
# 2. MOTOR DE CALCULO
# ================================================================

def magnus(Ti, HR):
    if HR <= 0:
        return -50.0
    a, b = 17.27, 237.7
    g = (a * Ti) / (b + Ti) + math.log(max(HR, 0.1) / 100.0)
    return round((b * g) / (a - g), 1)


def motor(W, H, n, Uf, Ug, Psi, ml, ms, mi, mt,
          Ti=20, Te=0, HR=50, zona=None, nombre="Caso",
          serie="70mm 5cam", acero="Acero 1.5mm", apertura="Abatible",
          vidriado="DVH Low-E 4-16-4 argon", espaciador="Warm-edge plastico"):

    if W <= 0 or H <= 0 or n <= 0:
        return {"error": "Dimensiones invalidas"}

    A = W * H
    adv = []

    wv = (W - 2 * ml - max(0, n - 1) * mt) / n
    hv = H - ms - mi

    if wv <= 0 or hv <= 0:
        return {"error": "Vidrio negativo wv=%.3f hv=%.3f" % (wv, hv)}

    pw = [round(wv, 4)] * n
    ph = [round(hv, 4)] * n

    Ag = wv * hv * n
    lg = 2.0 * (wv + hv) * n
    Af = A - Ag

    if Af <= 0:
        return {"error": "Area marco negativa Af=%.4f" % Af}

    prop = Ag / A
    if prop < 0.30:
        adv.append("Proporcion vidrio baja: %.1f%%" % (prop * 100))
    if prop > 0.88:
        adv.append("Proporcion vidrio alta: %.1f%%" % (prop * 100))

    ancho_ocu = 2 * ml + sum(pw) + max(0, n - 1) * mt
    if ancho_ocu > W * 1.005:
        return {"error": "Ancho ocupado (%.3f) > ventana (%.3f)" % (ancho_ocu, W)}

    Qm = Uf * Af
    Qv = Ug * Ag
    Qb = Psi * lg
    Qt = Qm + Qv + Qb
    Uw = Qt / A

    pm = Qm / Qt * 100 if Qt > 0 else 0
    pv = Qv / Qt * 100 if Qt > 0 else 0
    pb = Qb / Qt * 100 if Qt > 0 else 0

    Tr = magnus(Ti, HR)
    dT = Ti - Te
    Tsi = Ti - Uw * DB.Rsi * dT
    fRsi = (Tsi - Te) / dT if dT != 0 else 1.0

    cumple = None
    Umax = None
    if zona and zona in DB.NCH:
        Umax = DB.NCH[zona]["max"]
        cumple = round(Uw, 1) <= Umax

    perfil = DB.info_perfil(serie, acero, apertura)

    return {
        "nombre": nombre,
        "Uw": round(Uw, 1), "Uw_ex": round(Uw, 4),
        "A": round(A, 4), "Ag": round(Ag, 4), "Af": round(Af, 4),
        "lg": round(lg, 4), "n": n, "pw": pw, "ph": ph,
        "Uf": Uf, "Ug": Ug, "Psi": Psi,
        "Ti": Ti, "Te": Te, "HR": HR,
        "prop": round(prop * 100, 1),
        "Qm": round(Qm, 4), "Qv": round(Qv, 4), "Qb": round(Qb, 4),
        "pm": round(pm, 1), "pv": round(pv, 1), "pb": round(pb, 1),
        "Tr": Tr, "Tsi": round(Tsi, 1), "fRsi": round(fRsi, 4),
        "cond": Tsi < Tr, "moho": fRsi >= 0.70,
        "zona": zona, "Umax": Umax, "cumple": cumple,
        "ml": ml, "ms": ms, "mi": mi, "mt": mt,
        "W": W, "H": H,
        "serie": serie, "acero": acero, "apertura": apertura,
        "vidriado": vidriado, "espaciador": espaciador,
        "perfil": perfil, "adv": adv,
    }


# ================================================================
# 3. DIBUJO VENTANA REALISTA
# ================================================================

C_PVC = "#E8E0D0"
C_PVC_DARK = "#C8BBA8"
C_PVC_CAM = "#F5F0E8"
C_VIDRIO = "#B8D4E8"
C_VIDRIO_EDGE = "#8BAFC4"
C_ACERO = "#888888"
C_BURLETE = "#333333"
C_AIRE = "#E0F0FF"
C_ESPACIADOR = "#AAAAAA"


def dibujar_perfil(ax, x0, y0, w, h, cam, acero_mm):
    ax.add_patch(Rectangle((x0, y0), w, h,
                           fc=C_PVC, ec="#666666", lw=1.5, zorder=3))
    margen = w * 0.12
    cam_w = (w - 2 * margen) * 0.85
    cam_h_total = h - 2 * margen
    if cam > 0:
        cam_h = cam_h_total / cam * 0.75
        gap = cam_h_total / cam * 0.25
        for i in range(cam):
            cy = y0 + margen + i * (cam_h + gap)
            if cy + cam_h > y0 + h - margen:
                break
            ax.add_patch(Rectangle(
                (x0 + margen, cy), cam_w, cam_h,
                fc=C_PVC_CAM, ec=C_PVC_DARK, lw=0.5, zorder=4
            ))
    if acero_mm > 0:
        aw = w * 0.15
        ah = h * 0.70
        ax.add_patch(Rectangle(
            (x0 + w * 0.65, y0 + h * 0.15), aw, ah,
            fc=C_ACERO, ec="#555555", lw=0.8, zorder=5
        ))
        ax.text(x0 + w * 0.72, y0 + h * 0.5,
               "%.1f" % acero_mm, fontsize=5, ha="center", va="center",
               color="white", fontweight="bold", zorder=6)


def dibujar_vidrio(ax, x0, y0, w, h, tipo="DVH"):
    if "TVH" in tipo:
        nv = 3
    elif "DVH" in tipo:
        nv = 2
    else:
        nv = 1

    if nv == 1:
        ax.add_patch(Rectangle((x0, y0), w, h,
                               fc=C_VIDRIO, ec=C_VIDRIO_EDGE, lw=0.8, zorder=3, alpha=0.7))
    else:
        vw = w * 0.15
        gap = (w - nv * vw) / (nv - 1)
        for i in range(nv):
            vx = x0 + i * (vw + gap)
            ax.add_patch(Rectangle(
                (vx, y0), vw, h,
                fc=C_VIDRIO, ec=C_VIDRIO_EDGE, lw=0.8, zorder=3, alpha=0.7
            ))
            if "Low-E" in tipo and i == 0:
                ax.plot([vx + vw, vx + vw],
                       [y0 + h * 0.05, y0 + h * 0.95],
                       color="#DAA520", lw=1.5, zorder=4)
        for i in range(nv - 1):
            gx = x0 + (i + 1) * vw + i * gap
            ax.add_patch(Rectangle(
                (gx, y0 + h * 0.02), gap, h * 0.96,
                fc=C_AIRE, ec="none", alpha=0.5, zorder=2
            ))
            for sy in [y0, y0 + h * 0.95]:
                ax.add_patch(Rectangle(
                    (gx, sy), gap, h * 0.05,
                    fc=C_ESPACIADOR, ec="#777777", lw=0.5, zorder=4
                ))


def dibujar_ventana(r):
    fig_v, ax = plt.subplots(1, 1, figsize=(8, 8))
    W, H = r["W"], r["H"]
    ml, ms, mi, mt = r["ml"], r["ms"], r["mi"], r["mt"]
    n = r["n"]
    perfil = r["perfil"]

    ax.set_facecolor("#F8F8F8")

    # Marco inferior
    dibujar_perfil(ax, 0, 0, W, mi, perfil["camaras"], perfil["acero_mm"])
    # Marco superior
    dibujar_perfil(ax, 0, H - ms, W, ms, perfil["camaras"], perfil["acero_mm"])
    # Marco izquierdo
    dibujar_perfil(ax, 0, mi, ml, H - ms - mi, perfil["camaras"], perfil["acero_mm"])
    # Marco derecho
    dibujar_perfil(ax, W - ml, mi, ml, H - ms - mi, perfil["camaras"], perfil["acero_mm"])

    xs = ml
    for i in range(n):
        wv = r["pw"][i]
        hv = r["ph"][i]
        dibujar_vidrio(ax, xs, mi, wv, hv, r.get("vidriado", "DVH"))

        if perfil["burletes"] >= 1:
            for bx in [xs - 0.003, xs + wv + 0.001]:
                ax.plot([bx, bx], [mi, mi + hv],
                       color=C_BURLETE, lw=2, zorder=5)
        if perfil["burletes"] >= 2:
            for by in [mi - 0.003, mi + hv + 0.001]:
                ax.plot([xs, xs + wv], [by, by],
                       color=C_BURLETE, lw=2, zorder=5)

        if i < n - 1 and mt > 0:
            mx = xs + wv
            dibujar_perfil(ax, mx, mi, mt, H - ms - mi,
                          max(2, perfil["camaras"] - 1), perfil["acero_mm"])

        xs += wv + (mt if i < n - 1 else 0)

    # Cotas
    ax.annotate("", xy=(0, -0.03), xytext=(W, -0.03),
               arrowprops=dict(arrowstyle="<->", color="black", lw=1))
    ax.text(W / 2, -0.05, "%.0f mm" % (W * 1000),
           ha="center", fontsize=9, fontweight="bold")

    ax.annotate("", xy=(-0.03, 0), xytext=(-0.03, H),
               arrowprops=dict(arrowstyle="<->", color="black", lw=1))
    ax.text(-0.06, H / 2, "%.0f mm" % (H * 1000),
           ha="center", va="center", fontsize=9, fontweight="bold", rotation=90)

    ax.set_xlim(-0.1, W + 0.05)
    ax.set_ylim(-0.08, H + 0.05)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.set_title("SECCION DE VENTANA", fontsize=12, fontweight="bold", color="#1F4E79")

    return fig_v


# ================================================================
# 4. MAPA TERMICO
# ================================================================

def generar_mapa(r):
    fig_m, axes = plt.subplots(1, 2, figsize=(14, 6),
                                gridspec_kw={"width_ratios": [2, 1]})

    # Mapa
    ax = axes[0]
    nx = 160
    ny = max(50, int(160 * r["H"] / r["W"]))
    x = np.linspace(0, r["W"], nx)
    y = np.linspace(0, r["H"], ny)
    X, Y = np.meshgrid(x, y)
    U = np.full((ny, nx), r["Uf"])

    xs = r["ml"]
    for i in range(r["n"]):
        x1 = xs
        x2 = min(xs + r["pw"][i], r["W"] - r["ml"])
        y1 = r["mi"]
        y2 = min(r["mi"] + r["ph"][i], r["H"] - r["ms"])
        mask = (X >= x1) & (X <= x2) & (Y >= y1) & (Y <= y2)
        U[mask] = r["Ug"]
        xs = x2 + (r["mt"] if i < r["n"] - 1 else 0)

    dT = r["Ti"] - r["Te"]
    T = r["Ti"] - U * DB.Rsi * dT

    im = ax.pcolormesh(X, Y, T, cmap="RdYlBu_r", shading="nearest",
                      vmin=np.min(T) - 0.5, vmax=r["Ti"])

    Tmin = float(np.min(T))
    idx = np.unravel_index(np.argmin(T), T.shape)
    px, py = float(x[idx[1]]), float(y[idx[0]])
    ax.plot(px, py, "v", color="cyan", ms=10, mec="black", mew=1.5)

    Tr = r["Tr"]
    if np.min(T) < Tr < np.max(T):
        cs = ax.contour(X, Y, T, levels=[Tr],
                       colors=["lime"], linewidths=1.5, linestyles="--")
        ax.clabel(cs, fmt="Rocio %.1f" % Tr, fontsize=8)

    plt.colorbar(im, ax=ax, label="T (C)", shrink=0.8)
    ax.set_aspect("equal")
    ax.set_title("MAPA TERMICO (ILUSTRATIVO)", fontweight="bold", color="#1F4E79")
    ax.set_xlabel("Ancho (m)")
    ax.set_ylabel("Alto (m)")

    # Corte
    ax2 = axes[1]
    iy = np.unravel_index(np.argmin(T), T.shape)[0]
    Tc = T[iy, :]
    xc = X[0, :]
    ax2.fill_between(xc, Tc, r["Te"], alpha=0.2, color="steelblue")
    ax2.plot(xc, Tc, "b-", lw=2, label="Tsi")
    ax2.axhline(y=Tr, color="red", ls="--", lw=1.5, label="T rocio %.1f" % Tr)
    ax2.axhline(y=r["Ti"], color="green", ls=":", label="Ti %.0f" % r["Ti"])
    ax2.fill_between(xc, Tc, Tr, where=(Tc < Tr),
                    color="red", alpha=0.3, label="Condensacion")
    ax2.set_xlabel("Posicion (m)")
    ax2.set_ylabel("T (C)")
    ax2.set_title("Corte horizontal", fontweight="bold")
    ax2.legend(fontsize=8)
    ax2.grid(True, alpha=0.3)
    ax2.set_ylim(r["Te"] - 2, r["Ti"] + 2)

    plt.tight_layout()
    return fig_m


# ================================================================
# 5. GENERADOR EXCEL (con formulas vivas)
# ================================================================

def generar_excel(r):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Calculo"

    TF = Font(size=14, bold=True, color="FFFFFF")
    TFL = PatternFill("solid", fgColor="1F4E79")
    HF = Font(size=11, bold=True, color="FFFFFF")
    HFL = PatternFill("solid", fgColor="2E75B6")
    INP = PatternFill("solid", fgColor="FFF2CC")
    RES_FILL = PatternFill("solid", fgColor="C6EFCE")
    RF = Font(size=16, bold=True, color="006100")
    BD = Border(left=Side("thin"), right=Side("thin"),
                top=Side("thin"), bottom=Side("thin"))

    def t(row, col, txt, me=None):
        c = ws.cell(row=row, column=col, value=txt)
        c.font = TF; c.fill = TFL
        c.alignment = Alignment(horizontal="center", vertical="center")
        if me:
            ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=me)

    def h(row, col, txt):
        c = ws.cell(row=row, column=col, value=txt)
        c.font = HF; c.fill = HFL; c.border = BD
        c.alignment = Alignment(horizontal="center")

    def i(row, col, v=None):
        c = ws.cell(row=row, column=col, value=v)
        c.fill = INP; c.border = BD
        c.alignment = Alignment(horizontal="center")

    def l(row, col, txt):
        c = ws.cell(row=row, column=col, value=txt)
        c.border = BD

    def f(row, col, form, fmt="0.0000"):
        c = ws.cell(row=row, column=col, value=form)
        c.border = BD; c.number_format = fmt
        c.alignment = Alignment(horizontal="center")

    # Titulo + aviso
    ws.merge_cells("A1:F1")
    ws.cell(row=1, column=1, value="CALCULADORA Uw v6.0 INTERACTIVA").font = TF
    ws.cell(row=1, column=1).fill = TFL
    ws.merge_cells("A2:F2")
    ws.cell(row=2, column=1,
            value="Tsi/fRsi aprox. Mapas: usar app Streamlit."
           ).font = Font(size=9, italic=True, color="FF0000")

    # Perfil
    t(4, 1, "1. PERFIL", 3)
    l(5, 1, "Serie"); i(5, 2, r["serie"])
    l(6, 1, "Refuerzo"); i(6, 2, r["acero"])
    l(7, 1, "Apertura"); i(7, 2, r["apertura"])

    # Props
    t(9, 1, "2. PROPIEDADES", 3)
    l(10, 1, "Uf"); i(10, 2, r["Uf"]); l(10, 3, "W/m2K")
    l(11, 1, "Ug"); i(11, 2, r["Ug"]); l(11, 3, "W/m2K")
    l(12, 1, "Psi"); i(12, 2, r["Psi"]); l(12, 3, "W/mK")

    # Dims
    t(14, 1, "3. DIMENSIONES", 3)
    l(15, 1, "W"); i(15, 2, r["W"]); l(15, 3, "m")
    l(16, 1, "H"); i(16, 2, r["H"]); l(16, 3, "m")
    l(17, 1, "n"); i(17, 2, r["n"])

    # Marcos
    t(19, 1, "4. MARCOS", 3)
    l(20, 1, "ml"); i(20, 2, r["ml"]); l(20, 3, "m")
    l(21, 1, "ms"); i(21, 2, r["ms"]); l(21, 3, "m")
    l(22, 1, "mi"); i(22, 2, r["mi"]); l(22, 3, "m")
    l(23, 1, "mt"); i(23, 2, r["mt"]); l(23, 3, "m")

    # Geo
    t(25, 1, "5. GEOMETRIA", 3)
    l(26, 1, "wv"); f(26, 2, '=IFERROR((B15-2*B20-MAX(0,B17-1)*B23)/B17,"")', "0.000"); l(26, 3, "m")
    l(27, 1, "hv"); f(27, 2, "=B16-B21-B22", "0.000"); l(27, 3, "m")
    l(28, 1, "A"); f(28, 2, "=B15*B16"); l(28, 3, "m2")
    l(29, 1, "Ag"); f(29, 2, "=B26*B27*B17"); l(29, 3, "m2")
    l(30, 1, "Af"); f(30, 2, "=B28-B29"); l(30, 3, "m2")
    l(31, 1, "lg"); f(31, 2, "=2*(B26+B27)*B17"); l(31, 3, "m")

    # Componentes
    t(33, 1, "6. COMPONENTES", 3)
    l(34, 1, "Qm"); f(34, 2, "=B10*B30")
    l(35, 1, "Qv"); f(35, 2, "=B11*B29")
    l(36, 1, "Qb"); f(36, 2, "=B12*B31")

    # Uw
    l(37, 1, "Uw")
    uw_f = '=IFERROR(ROUND((B10*B30+B11*B29+B12*B31)/(B30+B29),1),"")'
    c = ws.cell(row=37, column=2, value=uw_f)
    c.font = RF; c.fill = RES_FILL; c.border = BD; c.number_format = "0.0"
    l(37, 3, "W/m2K")

    # Condensacion
    t(39, 1, "7. CONDENSACION", 3)
    l(40, 1, "Ti"); i(40, 2, r["Ti"]); l(40, 3, "C")
    l(41, 1, "Te"); i(41, 2, r["Te"]); l(41, 3, "C")
    l(42, 1, "HR"); i(42, 2, r["HR"]); l(42, 3, "%")
    l(43, 1, "Rsi"); ws.cell(row=43, column=2, value=0.13).border = BD

    l(44, 1, "T rocio")
    mag = ('=IFERROR((237.7*(17.27*B40/(237.7+B40)+LN(B42/100)))'
           '/(17.27-(17.27*B40/(237.7+B40)+LN(B42/100))),"")')
    f(44, 2, mag, "0.1")
    l(45, 1, "Tsi"); f(45, 2, '=IFERROR(B40-B37*B43*(B40-B41),"")', "0.1")
    l(46, 1, "fRsi"); f(46, 2, '=IFERROR((B45-B41)/(B40-B41),"")', "0.000")
    l(47, 1, "Cond?"); f(47, 2, '=IF(B45="","",IF(B45<B44,"SI","NO"))', "@")

    # NCh
    t(49, 1, "8. NCh 3137", 3)
    l(50, 1, "Zona"); i(50, 2, r["zona"] if r["zona"] else "Zona 4")
    l(51, 1, "Uw max"); i(51, 2, r["Umax"] if r["Umax"] else 3.0); l(51, 3, "W/m2K")
    l(52, 1, "Cumple?")
    f(52, 2, '=IF(OR(B37="",B51=""),"",IF(B37<=B51,"CUMPLE","NO CUMPLE"))', "@")

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 10

    # NCh hoja
    ws2 = wb.create_sheet("NCh3137")
    ws2.cell(row=1, column=1, value="Zona").font = HF
    ws2.cell(row=1, column=2, value="Uw max").font = HF
    ws2.cell(row=1, column=3, value="Ref").font = HF
    for idx, (z, d) in enumerate(DB.NCH.items(), 2):
        ws2.cell(row=idx, column=1, value=z)
        ws2.cell(row=idx, column=2, value=d["max"])
        ws2.cell(row=idx, column=3, value=d["ref"])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ================================================================
# 6. APP STREAMLIT
# ================================================================

def main():
    st.set_page_config(
        page_title="Calculadora Uw v6.0",
        page_icon="🏠",
        layout="wide"
    )

    st.title("🏠 Calculadora Uw v6.0")
    st.markdown("**NCh 3137 / ISO 10077-1** | Visualizacion en tiempo real")
    st.markdown("---")

    # Sidebar: TODOS los inputs
    with st.sidebar:
        st.header("📐 Configuracion")

        st.subheader("Perfil PVC")
        serie = st.selectbox("Serie", list(DB.PVC.keys()), index=3)
        acero = st.selectbox("Refuerzo", list(DB.ACERO.keys()), index=3)
        apertura = st.selectbox("Apertura", list(DB.APERTURA.keys()), index=4)

        Uf_auto = DB.Uf_pvc(serie, acero, apertura)
        st.info("Uf estimado: **%.2f** W/m2K" % Uf_auto)
        usar_Uf_auto = st.checkbox("Usar Uf estimado", value=True)

        st.subheader("Propiedades")
        if usar_Uf_auto:
            Uf = Uf_auto
        else:
            Uf = st.number_input("Uf (W/m2K)", 0.5, 10.0, 2.0, 0.1)

        vidriado = st.selectbox("Vidriado", list(DB.UG.keys()), index=8)
        Ug = DB.UG[vidriado]
        st.caption("Ug = %.1f W/m2K" % Ug)

        espaciador = st.selectbox("Espaciador", list(DB.PSI.keys()), index=3)
        tipo_psi = "LowE" if "Low-E" in vidriado else ("TVH" if "TVH" in vidriado else "DVH")
        Psi = DB.PSI[espaciador][tipo_psi]
        st.caption("Psi = %.3f W/mK (%s)" % (Psi, tipo_psi))

        st.subheader("Dimensiones")
        W = st.number_input("Ancho ventana (m)", 0.3, 5.0, 1.50, 0.05)
        H = st.number_input("Alto ventana (m)", 0.3, 4.0, 1.20, 0.05)
        n = st.number_input("N panos", 1, 6, 2, 1)

        st.subheader("Marcos")
        ml_d, ms_d, mi_d, mt_d = DB.marcos(apertura)
        usar_marcos_auto = st.checkbox("Usar marcos sugeridos", value=True)
        if usar_marcos_auto:
            ml, ms, mi, mt = ml_d, ms_d, mi_d, mt_d
        else:
            ml = st.number_input("ml lateral (m)", 0.02, 0.20, ml_d, 0.005)
            ms = st.number_input("ms superior (m)", 0.02, 0.20, ms_d, 0.005)
            mi = st.number_input("mi inferior (m)", 0.02, 0.20, mi_d, 0.005)
            mt = st.number_input("mt montante (m)", 0.00, 0.10, mt_d, 0.005)

        st.subheader("Clima")
        Ti = st.number_input("Ti interior (C)", 10.0, 30.0, 20.0, 1.0)
        Te = st.number_input("Te exterior (C)", -15.0, 15.0, 0.0, 1.0)
        HR = st.number_input("HR (%)", 20.0, 95.0, 50.0, 5.0)

        st.subheader("NCh 3137")
        zona = st.selectbox("Zona", list(DB.NCH.keys()), index=3)

    # CALCULAR
    r = motor(W, H, n, Uf, Ug, Psi, ml, ms, mi, mt,
              Ti=Ti, Te=Te, HR=HR, zona=zona,
              nombre="%s %s %s" % (apertura, serie, zona),
              serie=serie, acero=acero, apertura=apertura,
              vidriado=vidriado, espaciador=espaciador)

    if "error" in r:
        st.error("ERROR: %s" % r["error"])
        return

    # MOSTRAR RESULTADOS
    col1, col2, col3, col4 = st.columns(4)

    color_uw = "normal" if (r["cumple"] is None or r["cumple"]) else "inverse"
    col1.metric("Uw", "%.1f W/m2K" % r["Uw"])
    col2.metric("Tsi min", "%.1f C" % r["Tsi"])
    col3.metric("fRsi", "%.3f" % r["fRsi"])
    if r["cumple"] is not None:
        col4.metric("NCh 3137",
                   "CUMPLE" if r["cumple"] else "NO CUMPLE",
                   "%.1f margen" % (r["Umax"] - r["Uw"]) if r["cumple"] else "FALLA")

    if r["adv"]:
        for a in r["adv"]:
            st.warning(a)

    st.markdown("---")

    # DOS COLUMNAS: ventana + mapa
    col_a, col_b = st.columns(2)

    with col_a:
        st.subheader("Seccion de Ventana")
        fig_v = dibujar_ventana(r)
        st.pyplot(fig_v)
        plt.close(fig_v)

    with col_b:
        st.subheader("Mapa Termico + Corte")
        fig_m = generar_mapa(r)
        st.pyplot(fig_m)
        plt.close(fig_m)

    st.markdown("---")

    # DESGLOSE
    col_d1, col_d2 = st.columns(2)

    with col_d1:
        st.subheader("Desglose ISO 10077-1")
        st.markdown("""
        | Componente | Formula | W/K | %% |
        |---|---|---|---|
        | Marco | Uf x Af | %.3f | %.1f%% |
        | Vidrio | Ug x Ag | %.3f | %.1f%% |
        | Borde | Psi x lg | %.3f | %.1f%% |
        | **Total** | | **%.3f** | **100%%** |
        """ % (r["Qm"], r["pm"], r["Qv"], r["pv"], r["Qb"], r["pb"],
               r["Qm"] + r["Qv"] + r["Qb"]))

    with col_d2:
        st.subheader("Geometria")
        st.markdown("""
        | Parametro | Valor |
        |---|---|
        | Ventana | %.0f x %.0f mm |
        | Panos | %d |
        | Vidrio | %.0f x %.0f mm |
        | A total | %.4f m2 |
        | Ag | %.4f m2 (%.1f%%) |
        | Af | %.4f m2 |
        | lg | %.2f m |
        """ % (W * 1000, H * 1000, n,
               r["pw"][0] * 1000, r["ph"][0] * 1000,
               r["A"], r["Ag"], r["prop"], r["Af"], r["lg"]))

    st.markdown("---")

    # CONDENSACION
    st.subheader("Analisis de Condensacion")
    col_c1, col_c2 = st.columns(2)

    with col_c1:
        if r["cond"]:
            st.error("⚠️ RIESGO DE CONDENSACION: Tsi (%.1f C) < T rocio (%.1f C)" % (r["Tsi"], r["Tr"]))
        else:
            st.success("✅ Sin riesgo: Tsi (%.1f C) > T rocio (%.1f C)" % (r["Tsi"], r["Tr"]))

    with col_c2:
        if r["moho"]:
            st.success("✅ fRsi = %.3f >= 0.70 (sin moho)" % r["fRsi"])
        else:
            st.error("⚠️ fRsi = %.3f < 0.70 (riesgo moho)" % r["fRsi"])

    st.markdown("---")

    # DESCARGAS
    st.subheader("📥 Descargas")
    col_dl1, col_dl2, col_dl3 = st.columns(3)

    with col_dl1:
        excel_buf = generar_excel(r)
        st.download_button(
            "📊 Descargar Excel (formulas vivas)",
            data=excel_buf,
            file_name="Calculadora_Uw_v6.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    with col_dl2:
        # Ventana PNG
        buf_v = io.BytesIO()
        fig_v2 = dibujar_ventana(r)
        fig_v2.savefig(buf_v, format="png", dpi=150, bbox_inches="tight", facecolor="white")
        plt.close(fig_v2)
        buf_v.seek(0)
        st.download_button("🖼 Descargar Ventana PNG", data=buf_v,
                          file_name="ventana.png", mime="image/png")

    with col_dl3:
        # Mapa PNG
        buf_m = io.BytesIO()
        fig_m2 = generar_mapa(r)
        fig_m2.savefig(buf_m, format="png", dpi=150, bbox_inches="tight", facecolor="white")
        plt.close(fig_m2)
        buf_m.seek(0)
        st.download_button("🗺 Descargar Mapa PNG", data=buf_m,
                          file_name="mapa_termico.png", mime="image/png")

    # DISCLAIMER
    st.markdown("---")
    st.caption(
        "⚠️ **AVISO**: Mapa termico ILUSTRATIVO (U por zonas). "
        "Psi_g solo en Uw global (ISO 10077-1). "
        "No es ISO 10077-2. Para certificacion usar THERM/Flixo. "
        "Valores Uf estimados para predimensionamiento."
    )


if __name__ == "__main__":
    main()
