"""
Verdichter-Diagramme: idealer und verlustbehafteter Kälteprozess aus EINER Excel-Datei
======================================================================================
Zeichnet das log p-h-Diagramm und das p-V-Diagramm. Druckverluste und Wirkungsgrad lassen
sich in der Excel einzeln zuschalten oder als Stufe 1, 2, 3 ... auswählen.

LIVE-MODUS (normaler Start):   python verdichter_diagramme.py
   Öffnet "Verdichter_Diagramme.xlsx". Gelbe Felder ändern -> Diagramm und Werte folgen automatisch.
   Feld "Alle Bilder speichern" auf "ja" stellen -> für jede Stufe entsteht ein eigenes Bild im Ordner "Diagramme".
   Beenden: Excel schließen oder hier Strg+C drücken.

EINMAL-MODUS:                  python verdichter_diagramme.py --einmal
   Für die geschlossene Excel: rechnet, schreibt die Ergebnisse hinein und speichert alle Bilder.

Einmalig installieren:   pip install CoolProp matplotlib openpyxl xlwings

Aufbau:  1 Excel-Zellen   2 Stoffwerte   3 Kreisprozess   4 Isolinien
         5 Zeichnen       6 Bilder       7 Ergebnistabellen   8 Einmal- und Live-Modus
Erstellt mit Unterstützung von Claude (KI).
"""
import argparse
import math
import sys
import time
from pathlib import Path

import matplotlib
matplotlib.use("agg")                        # Bilder werden gespeichert und in Excel gezeigt, kein eigenes Fenster
import matplotlib.pyplot as plt
import numpy as np
from CoolProp.CoolProp import PropsSI, set_reference_state
from matplotlib.ticker import FuncFormatter, NullFormatter, NullLocator
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as ExcelBild

HIER = Path(__file__).resolve().parent
STANDARD_DATEI = "Verdichter_Diagramme.xlsx"


class Eingabefehler(Exception):
    """Fehler, den man durch eine andere Eingabe in der Excel beheben kann."""


def komma(x, stellen=None):
    """Zahl als deutscher Text (Komma statt Punkt, echtes Minuszeichen)."""
    if stellen is not None:
        x = round(float(x), stellen) + 0.0   # vermeidet "-0,0"
    text = f"{x:g}" if stellen is None else f"{x:.{stellen}f}"
    return text.replace(".", ",").replace("-", "−")


# ===========================================================================
# 1. Was steht wo in der Excel?
# ===========================================================================
ZELLE = {"stoff": "C4", "t0": "C5", "tC": "C6", "ueh": "C7", "uk": "C8",
         "fall": "C11", "stufe": "C12", "diagramm": "C13", "ideal": "C14", "alle": "C15"}
# Zeile jedes Verlustes: Spalte C = ja/nein, D = Wert Fall A (realistisch), E = Wert Fall B (überhöht)
VERLUSTZEILE = {"V": 19, "SV": 20, "DV": 21, "eta": 22, "C": 23, "eps0": 24}
LINIENZEILE = {"isothermen": 28, "isentropen": 29, "isochoren": 30, "dampfgehalt": 31}
# Blatt "Stufen": Zeilen 5 bis 12, "ja" in der Spalte schaltet den Verlust in dieser Stufe ein
STUFENSPALTE = {"V": "B", "SV": "C", "eta": "D", "DV": "E", "C": "F"}
STUFENZEILEN = range(5, 13)
STATUSZELLE, BILDZELLE = "E1", "H3"

ZEICHEN = {"V": r"$\Delta p_V$", "SV": r"$\Delta p_{SV}$", "DV": r"$\Delta p_{DV}$", "C": r"$\Delta p_C$", "eta": r"$\eta_s$"}
KLARTEXT = {"V": "ΔpV", "SV": "ΔpSV", "DV": "ΔpDV", "C": "ΔpC", "eta": "ηs"}
DIAGRAMME = ("log p-h", "p-V")


def ist_ja(wert):
    return str(wert or "").strip().lower() == "ja"


def lies_eingaben(eingabe, stufen):
    """eingabe(zelle) und stufen(zelle) liefern den Inhalt einer Zelle der beiden Blätter."""
    def zahl(zelle, name, von, bis):
        w = eingabe(zelle)
        if isinstance(w, bool) or not isinstance(w, (int, float)):
            raise Eingabefehler(f'Blatt "Eingabe", Zelle {zelle}: {name} fehlt oder ist keine Zahl.')
        if not von <= w <= bis:
            raise Eingabefehler(f'Blatt "Eingabe", Zelle {zelle}: {name} muss zwischen {komma(von)} und {komma(bis)} liegen.')
        return float(w)

    ein = {"stoff": str(eingabe(ZELLE["stoff"]) or "").strip(),
           "t0": zahl(ZELLE["t0"], "Verdampfungstemperatur", -150, 200),
           "tC": zahl(ZELLE["tC"], "Verflüssigungstemperatur", -150, 400),
           "ueh": zahl(ZELLE["ueh"], "Überhitzung", 0, 100),
           "uk": zahl(ZELLE["uk"], "Unterkühlung", 0, 100),
           "fall": str(eingabe(ZELLE["fall"]) or "").strip().upper(),
           "diagramm": str(eingabe(ZELLE["diagramm"]) or "").strip(),
           "ideal": ist_ja(eingabe(ZELLE["ideal"])),
           "linien": {n: ist_ja(eingabe(f"C{z}")) for n, z in LINIENZEILE.items()}}
    if ein["fall"] not in ("A", "B"):
        raise Eingabefehler('Der Fall muss "A" oder "B" sein.')
    if ein["diagramm"] not in DIAGRAMME:
        raise Eingabefehler("Diagramm muss eines davon sein: " + ", ".join(DIAGRAMME))

    grenzen = {"V": ("Druckverlust Verdampfer", 0, 50), "SV": ("Druckverlust Saugventil", 0, 50),
               "DV": ("Druckverlust Druckventil", 0, 50), "C": ("Druckverlust Verflüssiger", 0, 50),
               "eta": ("isentroper Wirkungsgrad", 0.05, 1), "eps0": ("schädlicher Raum", 0, 0.5)}
    ein["wert"] = {fall: {n: zahl(f"{sp}{VERLUSTZEILE[n]}", *grenzen[n]) for n in VERLUSTZEILE}
                   for fall, sp in (("A", "D"), ("B", "E"))}
    schalter = {n: ist_ja(eingabe(f"C{z}")) for n, z in VERLUSTZEILE.items()}

    # Stufen: Liste von Mengen, z. B. {"V", "SV"}; der schädliche Raum gilt für alle Stufen mit Verlusten
    ein["stufen"] = []
    for z in STUFENZEILEN:
        if stufen(f"A{z}") in (None, ""):
            break
        an = {n for n, sp in STUFENSPALTE.items() if ist_ja(stufen(f"{sp}{z}"))}
        ein["stufen"].append(an | {"eps0"} if an and schalter["eps0"] else an)
    if not ein["stufen"]:
        raise Eingabefehler('Im Blatt "Stufen" ist keine Stufe eingetragen.')

    auswahl = eingabe(ZELLE["stufe"])
    if isinstance(auswahl, str) and auswahl.strip().lower() == "eigene":
        ein["stufe"], ein["an"] = None, {n for n, ja in schalter.items() if ja}
    else:
        try:
            ein["stufe"] = int(auswahl)
            ein["an"] = ein["stufen"][ein["stufe"] - 1]
            assert ein["stufe"] >= 1
        except (TypeError, ValueError, IndexError, AssertionError):
            raise Eingabefehler(f'Stufe muss "eigene" oder eine Zahl von 1 bis {len(ein["stufen"])} sein.') from None
    pruefe_prozess(ein)
    return ein


def pruefe_prozess(ein):
    stoff = ein["stoff"]
    try:
        t_krit = PropsSI("Tcrit", stoff) - 273.15
    except ValueError:
        raise Eingabefehler(f'CoolProp kennt das Kältemittel "{stoff}" nicht.') from None
    set_reference_state(stoff, "IIR")        # h = 200 kJ/kg, s = 1 kJ/(kg K) bei 0 °C, siedende Flüssigkeit
    if ein["tC"] >= t_krit - 1:
        raise Eingabefehler(f"tC = {komma(ein['tC'])} °C ist zu hoch, kritische Temperatur von {stoff}: {komma(t_krit, 1)} °C.")
    if ein["t0"] >= ein["tC"]:
        raise Eingabefehler("Die Verdampfungstemperatur muss kleiner sein als die Verflüssigungstemperatur.")
    if ein["t0"] + 273.15 <= PropsSI("Ttriple", stoff):
        raise Eingabefehler(f"t0 = {komma(ein['t0'])} °C liegt unter dem Tripelpunkt von {stoff}.")
    p0 = stoffwert(stoff, "p", t=ein["t0"], x=1)
    for fall, w in ein["wert"].items():
        if w["V"] + w["SV"] > 0.9 * p0:
            raise Eingabefehler(f"Fall {fall}: Druckverluste der Saugseite ({komma(w['V'] + w['SV'], 2)} bar) sind zu groß "
                                f"für p0 = {komma(p0, 2)} bar.")
        p_max = stoffwert(stoff, "p", t=ein["tC"], x=1) + w["DV"] + w["C"]
        if p_max >= 0.98 * PropsSI("Pcrit", stoff) / 1e5:
            raise Eingabefehler(f"Fall {fall}: Mit den Druckverlusten der Druckseite wird der kritische Druck erreicht.")


# ===========================================================================
# 2. Stoffwerte aus CoolProp, in den Einheiten der Arbeit
# ===========================================================================
# Größe: (Name in CoolProp, Umrechnungsfaktor, Verschiebung)
EINHEIT = {"p": ("P", 1e5, 0), "t": ("T", 1, 273.15), "h": ("H", 1e3, 0), "s": ("S", 1e3, 0), "x": ("Q", 1, 0), "rho": ("D", 1, 0)}


def stoffwert(stoff, gesucht, **bekannt):
    """p in bar, t in °C, h in kJ/kg, s in kJ/(kg K), rho in kg/m³, v in m³/kg, x = Dampfgehalt.
    Beispiel: stoffwert("R600a", "h", p=4.65, t=30). Mit Zahlenreihen ergibt nicht Berechenbares NaN."""
    if gesucht == "v":
        return 1 / stoffwert(stoff, "rho", **bekannt)
    (n1, w1), (n2, w2) = bekannt.items()
    (c1, f1, d1), (c2, f2, d2), (c3, f3, d3) = EINHEIT[n1], EINHEIT[n2], EINHEIT[gesucht]
    if np.ndim(w1) == 0 and np.ndim(w2) == 0:
        return (PropsSI(c3, c1, w1 * f1 + d1, c2, w2 * f2 + d2, stoff) - d3) / f3
    a, b = np.broadcast_arrays(np.asarray(w1, float) * f1 + d1, np.asarray(w2, float) * f2 + d2)
    try:
        y = np.asarray(PropsSI(c3, c1, np.array(a), c2, np.array(b), stoff), float)
    except ValueError:
        return np.full(a.shape, np.nan)
    return (np.where(np.isfinite(y), y, np.nan) - d3) / f3


def punkt(stoff, p, h):
    return {"p": p, "h": h, **{g: stoffwert(stoff, g, p=p, h=h) for g in ("t", "s", "v")}}


# ===========================================================================
# 3. Kreisprozess mit frei zuschaltbaren Verlusten
# ===========================================================================
def kreislauf(ein, an, wert):
    """an = Menge der eingeschalteten Verluste, z. B. {"V", "SV"}; wert = Zahlenwerte des Falls.

    Punkte:  4 -> E  Verdampfer (Druck fällt um ΔpV)       E -> 1  Saugventil (Drosselung, h = konst.)
             1 -> Z  Verdichtung im Zylinder               Z -> 2  Druckventil (Drosselung, h = konst.)
             2 -> 3  Verflüssiger (Druck fällt um ΔpC)     3 -> 4  Drosselorgan (h = konst.)              """
    stoff = ein["stoff"]
    dp = {n: wert[n] if n in an else 0.0 for n in ("V", "SV", "DV", "C")}
    eta = wert["eta"] if "eta" in an else 1.0
    eps0 = wert["eps0"] if "eps0" in an else 0.0

    # Drücke
    p4 = stoffwert(stoff, "p", t=ein["t0"], x=1)
    p3 = stoffwert(stoff, "p", t=ein["tC"], x=1)           # tC gilt am Austritt des Verflüssigers
    pE = p4 - dp["V"]
    p1 = pE - dp["SV"]
    p2 = p3 + dp["C"]
    pZ = p2 + dp["DV"]

    # Enthalpien: Überhitzung und Unterkühlung ab der Tau- bzw. Siedelinie
    hE = stoffwert(stoff, "h", p=pE, x=1)
    if ein["ueh"] > 0.01:
        hE = stoffwert(stoff, "h", p=pE, t=stoffwert(stoff, "t", p=pE, x=1) + ein["ueh"])
    h3 = stoffwert(stoff, "h", p=p3, x=0)
    if ein["uk"] > 0.01:
        h3 = stoffwert(stoff, "h", p=p3, t=stoffwert(stoff, "t", p=p3, x=0) - ein["uk"])
    s1 = stoffwert(stoff, "s", p=p1, h=hE)
    h2s = stoffwert(stoff, "h", p=pZ, s=s1)
    h2 = hE + (h2s - hE) / eta

    z = {"stoff": stoff, "an": set(an), "dp": dp, "eta": eta, "eps0": eps0,
         "E": punkt(stoff, pE, hE), "1": punkt(stoff, p1, hE), "2s": punkt(stoff, pZ, h2s), "Z": punkt(stoff, pZ, h2),
         "2": punkt(stoff, p2, h2), "3": punkt(stoff, p3, h3), "4": punkt(stoff, p4, h3)}
    z["w"], z["q0"] = h2 - hE, hE - h3                     # technische Arbeit, Kälteleistung je kg
    z["eps"], z["pi"] = z["q0"] / z["w"], pZ / p1          # Leistungszahl, Druckverhältnis im Zylinder
    spiel = arbeitsspiel(z)
    z["lam"] = max(spiel["lam"], 0.0)                      # Liefergrad durch Rückexpansion
    z["qv"] = z["lam"] / z["1"]["v"] * z["q0"]             # volumetrische Kälteleistung in kJ/m³
    return z


def verdichtung(z, n=200):
    """Verlauf 1 -> Z mit gleichbleibendem isentropem Wirkungsgrad: p, h"""
    p = np.geomspace(z["1"]["p"], z["Z"]["p"], n)
    h1 = z["1"]["h"]
    return p, h1 + (stoffwert(z["stoff"], "h", p=p, s=z["1"]["s"]) - h1) / z["eta"]


def verlauf(z):
    """Ganzer Kreisprozess als Linienzug p, h im log p-h-Diagramm."""
    def strecke(a, b, n):                                  # gerade Verbindung zweier Punkte
        return np.linspace(z[a]["p"], z[b]["p"], n), np.linspace(z[a]["h"], z[b]["h"], n)
    drossel = np.geomspace(z["3"]["p"], z["4"]["p"], 60), np.full(60, z["3"]["h"])
    teile = [strecke("4", "E", 120), strecke("E", "1", 8), verdichtung(z), strecke("Z", "2", 8), strecke("2", "3", 250), drossel]
    return tuple(np.concatenate(t) for t in zip(*teile))


def arbeitsspiel(z, eps0=None):
    """p-V-Verlauf im Zylinder, bezogen auf das Hubvolumen VH = 1"""
    eps0 = z["eps0"] if eps0 is None else eps0
    p, h = verdichtung(z)
    v = stoffwert(z["stoff"], "v", p=p, h=h)
    pr = np.geomspace(z["Z"]["p"], z["1"]["p"], 200)       # Rückexpansion des Restgases, isentrop
    vr = stoffwert(z["stoff"], "v", p=pr, s=z["Z"]["s"])
    Vr = eps0 * vr / vr[0]
    return {"p": p, "V": (1 + eps0) * v / v[0], "pr": pr, "Vr": Vr, "lam": 1 + eps0 - Vr[-1]}


# ===========================================================================
# 4. Achsen und Isolinien des log p-h-Diagramms, passend zu jedem Kältemittel
# ===========================================================================
def runde(x, stufen, auf):
    zehner = 10 ** math.floor(math.log10(x))
    if auf:
        return next(s * zehner for s in stufen if s * zehner >= x * 0.999)
    return next(s * zehner for s in reversed(stufen) if s * zehner <= x * 1.001)


SPEICHER = {}                                # schon berechnete Linien, damit der Live-Modus schnell reagiert


def berechne_linien(stoff, p_unten, h_rechts):
    """Achsengrenzen und Linien {Art: [(Wert, h, p, Trennstelle), ...]}"""
    p_krit, t_krit = PropsSI("Pcrit", stoff) / 1e5, PropsSI("Tcrit", stoff) - 273.15
    t_max = PropsSI("Tmax", stoff) - 273.15
    p_tripel = PropsSI("P", "T", PropsSI("Ttriple", stoff) + 0.1, "Q", 1, stoff) / 1e5
    p_min = max(runde(p_unten * 0.75, (1, 1.5, 2, 3, 5, 7), auf=False), p_tripel * 1.05)
    p_max = runde(p_krit * 1.25, (1, 2, 5, 10), auf=True)
    if (stoff, p_min, round(h_rechts, 3)) in SPEICHER:
        return SPEICHER[stoff, p_min, round(h_rechts, 3)]
    w = lambda g, **b: stoffwert(stoff, g, **b)

    # Siede- und Taulinie, zum kritischen Punkt hin enger gestuft
    t_min = w("t", p=p_min, x=0)
    t = t_krit - (t_krit - t_min) * np.linspace(1, 0.015, 150) ** 2
    ps, pt, hs, ht = w("p", t=t, x=0), w("p", t=t, x=1), w("h", t=t, x=0), w("h", t=t, x=1)
    st, rt = w("s", t=t, x=1), w("rho", t=t, x=1)
    h_krit = (hs[-1] + ht[-1]) / 2
    grenze = [(0, np.append(hs, h_krit), np.append(ps, p_krit), None), (1, np.append(ht, h_krit), np.append(pt, p_krit), None)]

    breite = ht[0] - hs[0]
    h_min, h_max = hs[0] - 0.05 * breite, max(np.nanmax(ht), h_rechts) + 0.18 * breite
    reihe = np.geomspace(p_max, p_min, 300)
    linien = {"grenze": grenze, "isothermen": [], "isentropen": [], "isochoren": [], "dampfgehalt": []}

    t_ende = min(w("t", p=p_max, h=h_max), t_max)
    schritt = 10 if t_ende - t_min < 280 else 20
    for ti in np.arange(math.ceil(t_min / schritt) * schritt, t_ende, schritt):
        if ti < t_krit - 0.3:                              # Flüssigkeit, Nassdampf, Heißdampf
            a, b = w("p", t=ti, x=0), w("p", t=ti, x=1)
            pf, pg = np.geomspace(p_max, a * 1.0005, 40), np.geomspace(b * 0.9995, p_min, 60)
            h = np.concatenate([w("h", t=ti, p=pf), [w("h", t=ti, x=0), w("h", t=ti, x=1)], w("h", t=ti, p=pg)])
            linien["isothermen"].append((ti, h, np.concatenate([pf, [a, b], pg]), 41))
        else:
            linien["isothermen"].append((ti, w("h", t=ti, p=reihe), reihe, None))

    s_von, s_bis = np.nanmin(st), w("s", p=p_min, h=h_max)
    schritt = max(runde((s_bis - s_von) / 14, (1, 2, 5, 10), auf=True), 0.01)
    ordnung = np.argsort(pt)
    for s in np.arange(math.ceil(s_von / schritt) * schritt, s_bis, schritt):
        p = reihe[::-1]
        h = w("h", p=p, s=s)
        h[s < np.interp(p, pt[ordnung], st[ordnung], right=-np.inf)] = np.nan      # nur Heißdampf
        linien["isentropen"].append((s, h, p, None))

    v_von, v_bis = 1.3 / np.nanmax(rt), w("v", p=p_min, h=h_max)
    for zehner in range(math.floor(math.log10(v_von)), math.ceil(math.log10(v_bis)) + 1):
        for v in (m * 10.0 ** zehner for m in (1, 1.5, 2, 3, 5, 7)):
            if v_von < v < v_bis:
                ti = np.linspace(t_min, min(t_ende + 30, t_max), 400)
                ti = ti[1 / v < np.interp(ti, t, rt, right=np.inf)]                # nur Heißdampf
                if len(ti) > 1:
                    linien["isochoren"].append((v, w("h", t=ti, rho=1 / v), w("p", t=ti, rho=1 / v), None))

    for x in np.arange(0.1, 0.95, 0.1):                    # h = h' + x (h'' − h')
        linien["dampfgehalt"].append((x, hs + x * (ht - hs), ps + x * (pt - ps), None))
    SPEICHER[stoff, p_min, round(h_rechts, 3)] = (h_min, h_max, p_min, p_max), linien
    return SPEICHER[stoff, p_min, round(h_rechts, 3)]


# ===========================================================================
# 5. Zeichnen
# ===========================================================================
SCHWARZ, ROT, GRAU, BLAU, FLAECHE = "#2B2B2B", "#C23B22", "#8A8A8A", "#4F7196", "#F3BDB1"
IDEAL = dict(color=SCHWARZ, lw=1.4, ls=(0, (4, 2)), zorder=6)
STIL = {"isothermen": ("#B4632A", "-", "Isothermen (t in °C)"),
        "isentropen": ("#2F6DA8", (0, (5, 2)), "Isentropen (s in kJ/(kg K))"),
        "isochoren": ("#2E8060", (0, (6, 2, 1, 2)), "Isochoren (v in m³/kg)"),
        "dampfgehalt": (GRAU, ":", "Dampfgehalt x")}
plt.rcParams.update({"font.family": ["Arial", "DejaVu Sans"], "mathtext.fontset": "custom", "mathtext.rm": "Arial",
                     "mathtext.it": "Arial:italic", "axes.linewidth": 0.8, "pdf.fonttype": 42})
if not any("arial" in f.name.lower() for f in matplotlib.font_manager.fontManager.ttflist):
    plt.rcParams.update({"font.family": "DejaVu Sans", "mathtext.fontset": "dejavusans"})


def schrift(ax, x, y, text, dx=0, dy=0, farbe=ROT, **mehr):
    """Text neben einen Punkt setzen, Abstand dx, dy in Schriftpunkten"""
    return ax.annotate(text, (x, y), xytext=(dx, dy), textcoords="offset points", color=farbe,
                       **{"ha": "center", "va": "center", "zorder": 9, **mehr})


def farbe_von(z):
    return ROT if z["an"] else SCHWARZ


def name2(z):
    return "2" if "eta" in z["an"] else "$2_s$"


class Beschrifter:
    """Setzt Zahlen auf Isolinien und lässt sie weg, wo kein Platz ist."""

    def __init__(self, ax):
        self.ax, self.belegt = ax, []
        self.zeichner = ax.figure.canvas.get_renderer()

    def sperre_linie(self, h, p):
        for x, y in self.ax.transData.transform(np.column_stack([h, p])):
            self.belegt.append((x - 5, y - 5, x + 5, y + 5))

    def sperre_text(self, text):
        self.belegt.append(tuple(text.get_window_extent(self.zeichner).extents))

    def setze(self, h, p, text, farbe, stellen):
        """stellen: gewünschte Positionen, 0 = Anfang und 1 = Ende des sichtbaren Teils der Linie"""
        (h0, h1), (p0, p1) = self.ax.get_xlim(), self.ax.get_ylim()
        gut = np.isfinite(h) & np.isfinite(p) & (h > h0) & (h < h1) & (p > p0) & (p < p1)
        if gut.sum() < 2:
            return
        q = self.ax.transData.transform(np.column_stack([h[gut], p[gut]]))
        weg = np.append(0, np.cumsum(np.hypot(*np.diff(q, axis=0).T)))
        if weg[-1] < 45:
            return
        rahmen = self.ax.get_window_extent(self.zeichner)
        for f in stellen:
            s = np.clip(f * weg[-1], 6, weg[-1] - 6)
            (x0, x, x1), (y0, y, y1) = (np.interp([s - 6, s, s + 6], weg, q[:, i]) for i in (0, 1))
            winkel = (math.degrees(math.atan2(y1 - y0, x1 - x0)) + 90) % 180 - 90
            t = self.ax.text(*self.ax.transData.inverted().transform((x, y)), text, color=farbe, fontsize=10, rotation=winkel,
                             rotation_mode="anchor", ha="center", va="center", zorder=4,
                             bbox=dict(boxstyle="square,pad=0.2", fc="white", ec="none"))
            b = t.get_window_extent(self.zeichner).extents
            innen = b[0] > rahmen.x0 + 2 and b[2] < rahmen.x1 - 2 and b[1] > rahmen.y0 + 2 and b[3] < rahmen.y1 - 2
            if innen and all(b[2] < c[0] or b[0] > c[2] or b[3] < c[1] or b[1] > c[3] for c in self.belegt):
                self.belegt.append((b[0] - 2, b[1] - 2, b[2] + 2, b[3] + 2))
                return
            t.remove()


def zeichne_logph(ax, ein, z, ideal, rand):
    """rand = Prozess mit allen Verlusten: legt die Achsen fest, damit alle Stufen gleich skaliert sind"""
    (h_min, h_max, p_min, p_max), linien = berechne_linien(ein["stoff"], rand["1"]["p"], rand["2"]["h"])
    ax.set_yscale("log")
    ax.set_xlim(h_min, h_max); ax.set_ylim(p_min, p_max)
    marken = [s * 10.0 ** e for e in range(-3, 4) for s in (1, 2, 3, 5, 7)]
    ax.set_yticks([m for m in marken if p_min * 0.999 <= m <= p_max * 1.001])
    ax.yaxis.set_major_formatter(FuncFormatter(lambda y, _: komma(y)))
    ax.yaxis.set_minor_formatter(NullFormatter()); ax.yaxis.set_minor_locator(NullLocator())
    ax.xaxis.set_major_locator(plt.MaxNLocator(10, steps=[1, 2, 5, 10]))

    for art in STIL:
        if ein["linien"][art]:
            for i, (_, h, p, _) in enumerate(linien[art]):
                ax.plot(h, p, color=STIL[art][0], ls=STIL[art][1], lw=0.7, zorder=2, label=STIL[art][2] if i == 0 else None)
    for _, h, p, _ in linien["grenze"]:
        ax.plot(h, p, color="#1A1A1A", lw=1.8, zorder=3)

    p, h = verlauf(z)
    farbe = farbe_von(z)
    if ideal:
        pi, hi = verlauf(ideal)
        ax.plot(hi, pi, **IDEAL)
    ax.plot(h, p, color=farbe, lw=2.6, zorder=5, solid_joinstyle="round")
    ax.figure.canvas.draw()                                # Achsen festlegen, bevor Texte gemessen werden
    d = 13
    texte = []
    hinten = {"bbox": dict(boxstyle="square,pad=0.12", fc="white", ec="none")}
    for n, name, dx, dy in (("1", "1", d, -4), ("2", name2(z), d, 4), ("3", "3", -d * 0.8, d * 0.8), ("4", "4", -d * 0.8, -d * 0.8)):
        ax.plot(z[n]["h"], z[n]["p"], "o", ms=6, color=farbe, zorder=8)
        texte.append(schrift(ax, z[n]["h"], z[n]["p"], name, dx, dy, farbe, fontweight="bold", **hinten))
    # Verluste beschriften; ist ein Druckverlust im Bild sehr klein, rückt der Text unter bzw. über den Punkt
    hoehe = lambda a, b: abs(np.diff(ax.transData.transform([(z[a]["h"], z[a]["p"]), (z[b]["h"], z[b]["p"])])[:, 1])[0]) * 72 / ax.figure.dpi
    f = 1.3
    if z["dp"]["V"]:
        texte.append(schrift(ax, z["4"]["h"] + 0.4 * (z["E"]["h"] - z["4"]["h"]), z["4"]["p"] - 0.4 * z["dp"]["V"], ZEICHEN["V"], 0, -10 * f, **hinten))
    if z["dp"]["SV"]:
        if hoehe("E", "1") > 13 * f:
            texte.append(schrift(ax, z["1"]["h"], math.sqrt(z["E"]["p"] * z["1"]["p"]), ZEICHEN["SV"], -6, 0, ha="right", **hinten))
        else:
            texte.append(schrift(ax, z["1"]["h"], z["1"]["p"], ZEICHEN["SV"], -8, -9 * f, ha="right", **hinten))
    if z["dp"]["DV"]:
        texte.append(schrift(ax, z["Z"]["h"], z["Z"]["p"], ZEICHEN["DV"], 0, 11 * f, **hinten))
    if z["dp"]["C"]:
        texte.append(schrift(ax, (z["2"]["h"] + z["3"]["h"]) / 2, (z["2"]["p"] + z["3"]["p"]) / 2, ZEICHEN["C"], 0, 10 * f, **hinten))

    # Zahlen an den Isolinien
    b = Beschrifter(ax)
    b.sperre_linie(h, p)
    if ideal:
        b.sperre_linie(hi, pi)
    for t in texte:
        b.sperre_text(t)
    zahl = {"isothermen": lambda w: komma(w), "isentropen": lambda w: komma(w, 2), "isochoren": lambda w: komma(w),
            "dampfgehalt": lambda w: "x = " + komma(w, 1)}
    stellen = {"isentropen": (0.94, 0.88, 0.8, 0.7, 0.55, 0.4), "isochoren": (0.9, 0.82, 0.74, 0.64, 0.5), "dampfgehalt": (0.05, 0.1, 0.16)}
    for art in STIL:
        for wert, h, p, trenn in linien[art] if ein["linien"][art] else ():
            if art != "isothermen":
                b.setze(h, p, zahl[art](wert), STIL[art][0], stellen[art])
            elif trenn is None:
                b.setze(h, p, zahl[art](wert), STIL[art][0], (0.96, 0.9, 0.84))
            else:                                      # einmal in der Flüssigkeit, einmal im Heißdampf
                b.setze(h[:trenn], p[:trenn], zahl[art](wert), STIL[art][0], (0.08, 0.2, 0.35))
                b.setze(h[trenn:], p[trenn:], zahl[art](wert), STIL[art][0], (0.93, 0.85, 0.75))
    return "spezifische Enthalpie $h$ in kJ/kg", "Druck $p$ in bar (logarithmisch)"


def zeichne_pv(ax, ein, z, ideal, rand, ausschnitt=False):
    a, pC, p0 = arbeitsspiel(z), z["2"]["p"], z["4"]["p"]
    if ausschnitt:                                         # nur die Saugseite
        ax.set_ylim(rand["1"]["p"] - 0.25 * (p0 - rand["1"]["p"]) - 0.02 * p0, p0 + 0.35 * (p0 - rand["1"]["p"]) + 0.03 * p0)
    else:
        ax.set_ylim(-0.06 * rand["Z"]["p"], rand["Z"]["p"] * 1.17)
    ax.set_xlim(-0.04, 1.14)

    def flaeche(unten, oben):                              # Teil des Arbeitsspiels zwischen zwei Drücken
        if oben > unten:
            p = np.linspace(unten, oben, 60)
            ax.fill_betweenx(p, np.interp(p, a["pr"][::-1], a["Vr"][::-1]), np.interp(p, a["p"], a["V"]), color=FLAECHE, lw=0, zorder=1)
    flaeche(z["1"]["p"], z["E"]["p"]); flaeche(pC, z["Z"]["p"])
    if ideal:
        i = arbeitsspiel(ideal)
        ax.plot(np.r_[i["Vr"], i["V"], i["Vr"][0]], np.r_[i["pr"], i["p"], i["pr"][0]], **IDEAL)
    farbe = farbe_von(z)
    ax.plot(np.r_[a["Vr"], a["V"], a["Vr"][0]], np.r_[a["pr"], a["p"], a["pr"][0]], color=farbe, lw=2.2, zorder=5, solid_joinstyle="round")
    unten_, oben_ = ax.get_ylim()
    for V, p, name, dx, dy in ((a["V"][0], a["p"][0], "1", 5, -8), (a["V"][-1], a["p"][-1], name2(z), 10, 4), (a["Vr"][0], a["pr"][0], "3", -4 if z["eps0"] else 0, 9),
                               (a["Vr"][-1], a["pr"][-1], "4", 5, -8)):
        if unten_ < p < oben_:
            ax.plot(V, p, "o", ms=5, color=farbe, zorder=8)
            schrift(ax, V, p, name, dx, dy, farbe)
    if ausschnitt:
        for n, p in (("SV", (z["1"]["p"] + z["E"]["p"]) / 2), ("V", (p0 + z["E"]["p"]) / 2)):
            if z["dp"][n]:                                 # Text mittig zwischen Rückexpansion und Verdichtung
                schrift(ax, (np.interp(p, a["pr"][::-1], a["Vr"][::-1]) + np.interp(p, a["p"], a["V"])) / 2, p, ZEICHEN[n])
        if z["dp"]["V"]:
            ax.axhline(z["E"]["p"], color=GRAU, lw=0.8, ls=":", zorder=2)
        schrift(ax, 1.12, p0, "$p_0$", 0, 8, BLAU, ha="right")
    elif z["dp"]["DV"]:
        schrift(ax, a["V"][-1], (pC + z["Z"]["p"]) / 2, ZEICHEN["DV"], 20, -3, ha="left")
    return "Zylindervolumen $V/V_H$", "Druck $p$ in bar"


# ===========================================================================
# 6. Bilder
# ===========================================================================
def prozesse(ein, fall):
    """Idealer Prozess, alle Stufen eines Falls und der Prozess mit den größten Verlusten (für die Achsen)"""
    w = ein["wert"][fall]
    stufen = [kreislauf(ein, an, w) for an in ein["stufen"]]
    return kreislauf(ein, set(), w), stufen, kreislauf(ein, set(VERLUSTZEILE) - ({"C"} if "C" not in set().union(ein["an"], *ein["stufen"]) else set()), w)


def verlusttext(z, wert):
    """eingeschaltete Verluste mit Zahlenwerten"""
    teile = [n for n in ("V", "SV", "DV", "C", "eta") if n in z["an"]]
    return ",  ".join(f"{ZEICHEN[n]} = {komma(wert[n], 2)}" + ("" if n == "eta" else " bar") for n in teile)


def achsentext(ax, texte):
    ax.set_xlabel(texte[0]); ax.set_ylabel(texte[1])
    if ax.get_yscale() != "log":
        ax.yaxis.set_major_locator(plt.MaxNLocator(7, steps=[1, 2, 2.5, 5, 10]))
        ax.xaxis.set_major_locator(plt.MaxNLocator(6, steps=[1, 2, 5, 10]))
        ax.yaxis.set_major_formatter(FuncFormatter(lambda y, _: komma(round(y, 6))))
    ax.xaxis.set_major_formatter(FuncFormatter(lambda x, _: komma(round(x, 6))))


def einzelbild(ein, art, z, ideal, rand, fall, datei, nummer=None):
    """Ein Diagramm eines Prozesses, der ideale Prozess liegt gestrichelt dahinter.
    Größe so gewählt, dass die Schrift bei 16 cm Bildbreite in Word lesbar bleibt (zwei Bilder je Seite)."""
    logph = art == "log p-h"
    plt.rcParams["font.size"] = 12
    zeige_ideal = ideal if ein["ideal"] and z["an"] else None
    if logph:
        fig, ax = plt.subplots(figsize=(9.4, 6.9))
        fig.subplots_adjust(left=0.08, right=0.985, top=0.865, bottom=0.185)
        achsentext(ax, zeichne_logph(ax, ein, z, zeige_ideal, rand))
    else:
        fig, achsen = plt.subplots(1, 2, figsize=(9.4, 6.0), width_ratios=(1.25, 1))
        fig.subplots_adjust(left=0.075, right=0.985, top=0.79, bottom=0.17, wspace=0.2)
        for ax, ausschnitt, titel in zip(achsen, (False, True), ("a)  gesamtes Arbeitsspiel", "b)  Ausschnitt Saugseite")):
            achsentext(ax, zeichne_pv(ax, ein, z, zeige_ideal, rand, ausschnitt))
            ax.set_title(titel, loc="left", fontsize=12)
        achsen[1].set_ylabel("")

    titel = f"{art}-Diagramm {ein['stoff']}" + (f", Stufe {nummer}" if nummer else "") + (f", Fall {fall}" if z["an"] else "")
    werte = [rf"$\varepsilon_K$ = {komma(z['eps'], 2)}", f"$w_t$ = {komma(z['w'], 1)} kJ/kg", f"$q_0$ = {komma(z['q0'], 1)} kJ/kg",
             f"$t_2$ = {komma(z['2']['t'], 1)} °C"] if logph else [f"$w_t$ = {komma(z['w'], 1)} kJ/kg", f"Liefergrad {komma(z['lam'], 2)}"]
    werte.append(f"Druckverhältnis {komma(z['pi'], 1)}")
    links, h = fig.axes[0].get_position().x0, fig.get_figheight()
    fig.text(links, 1 - 0.33 / h, titel, fontsize=14, fontweight="bold")
    verluste = "ideal, ohne Verluste" if not z["an"] - {"eps0"} else "Verluste:  " + verlusttext(z, ein["wert"][fall])
    if z["eps0"] and not logph:
        verluste += rf",  $\varepsilon_0$ = {komma(z['eps0'] * 100, 1)} %"
    fig.text(links, 1 - 0.58 / h, verluste, color=farbe_von(z))
    fig.text(links, 1 - 0.82 / h, "   |   ".join(werte), color="#444444")
    griffe = [(plt.Line2D([], [], color=farbe_von(z), lw=2.4), "Prozess mit Verlusten" if z["an"] else "idealer Prozess")]
    if zeige_ideal:
        griffe.append((plt.Line2D([], [], **IDEAL), "idealer Prozess"))
    griffe.append((plt.Line2D([], [], color="#1A1A1A", lw=1.8), "Siede- und Taulinie") if logph else
                  (plt.Rectangle((0, 0), 1, 1, fc=FLAECHE), "Drosselverluste der Ventile"))
    griffe += list(zip(*fig.axes[0].get_legend_handles_labels()))
    fig.legend(*zip(*griffe), loc="lower center", ncols=3, frameon=False, handlelength=2.6, columnspacing=1.8, fontsize=11)
    return speichere(fig, datei, 300)


def schadraumbild(ein, datei):
    """Einfluss des schädlichen Raumes: Arbeitsspiel (Fall A) und Liefergrad"""
    plt.rcParams["font.size"] = 9
    fig, (ax, li) = plt.subplots(1, 2, figsize=(6.3, 3.4), layout="constrained")
    ideal = kreislauf(ein, set(), ein["wert"]["A"])
    voll = {f: kreislauf(ein, ein["stufen"][-1] | {"eps0"}, ein["wert"][f]) for f in "AB"}
    i = arbeitsspiel(ideal, 0)
    ax.plot(np.r_[i["Vr"], i["V"], i["Vr"][0]], np.r_[i["pr"], i["p"], i["pr"][0]], label="ideal", **IDEAL)
    for e, farbe in ((0.02, ROT), (0.04, "#E08A3C"), (0.06, "#3F7CAC")):
        a = arbeitsspiel(voll["A"], e)
        if a["lam"] > 0:
            ax.plot(np.r_[a["Vr"], a["V"], a["Vr"][0]], np.r_[a["pr"], a["p"], a["pr"][0]], color=farbe, lw=1.7, label=rf"$\varepsilon_0$ = {komma(e * 100)} %")
            ax.plot(a["Vr"][-1], a["pr"][-1], "o", ms=4, color=farbe)
            schrift(ax, a["Vr"][-1], a["pr"][-1], "4", 0, -8, farbe)
    ax.set_xlim(-0.04, 1.14); ax.set_ylim(-0.04 * voll["A"]["Z"]["p"], voll["A"]["Z"]["p"] * 1.1)
    ax.legend(loc="upper right", frameon=False); ax.set_title("a)  Arbeitsspiel, Fall A", loc="left", fontsize=9)
    e = np.linspace(0, 0.08, 41)
    for z, name, stil in ((ideal, "ohne Druckverluste", IDEAL), (voll["A"], "Fall A", dict(color="#3F7CAC", lw=1.8, ls="-.")), (voll["B"], "Fall B", dict(color=ROT, lw=1.8))):
        lam = np.array([arbeitsspiel(z, x)["lam"] for x in e])
        li.plot(e[lam >= 0] * 100, lam[lam >= 0], label=f"{name} (π = {komma(z['pi'], 1)})", **stil)
    li.set_xlim(0, 8); li.set_ylim(0, 1.32)
    li.legend(loc="upper right", frameon=False); li.set_title("b)  Liefergrad durch Rückexpansion", loc="left", fontsize=9)
    achsentext(ax, ("Zylindervolumen $V/V_H$", "Druck $p$ in bar"))
    achsentext(li, (r"relativer schädlicher Raum $\varepsilon_0$ in %", r"Liefergrad $\lambda$"))
    li.set_yticks(np.arange(0, 1.01, 0.2))
    return speichere(fig, datei, 300)


def speichere(fig, datei, dpi):
    datei.parent.mkdir(exist_ok=True)
    fig.savefig(datei, dpi=dpi)
    plt.close(fig)
    return datei


def dateiname(art):
    return art.replace(" ", "").replace("-", "")


def aktuelles_bild(ein, ordner):
    """Bild zur aktuellen Auswahl in der Excel"""
    ideal, _, rand = prozesse(ein, ein["fall"])
    z = kreislauf(ein, ein["an"], ein["wert"][ein["fall"]])
    return z, einzelbild(ein, ein["diagramm"], z, ideal, rand, ein["fall"], ordner / f"aktuell_{dateiname(ein['diagramm'])}.png", ein["stufe"])


def alle_bilder(ein, ordner):
    """Für den gewählten Fall: ein log p-h-Diagramm je Stufe, das p-V-Diagramm mit allen Verlusten und der schädliche Raum"""
    fall = ein["fall"]
    ideal, stufen, rand = prozesse(ein, fall)
    for nr, z in enumerate(stufen, 1):
        einzelbild(ein, "log p-h", z, ideal, rand, fall, ordner / f"logph_Fall{fall}_Stufe{nr}.png", nr)
    einzelbild(ein, "p-V", stufen[-1], ideal, rand, fall, ordner / f"pV_Fall{fall}_Stufe{len(stufen)}.png", len(stufen))
    schadraumbild(ein, ordner / "pV_Schadraum.png")
    return len(stufen) + 2


# ===========================================================================
# 7. Ergebnistabellen: {linke obere Zelle im Blatt "Ergebnisse": Zeilen}
# ===========================================================================
def ergebnisse(ein, z):
    fall = ein["fall"]
    stufenname = f"Stufe {ein['stufe']}" if ein["stufe"] else "eigene Auswahl"
    text = lambda an: " + ".join(KLARTEXT[n] for n in ("V", "SV", "DV", "C", "eta") if n in an) or "ideal"
    namen = (("4", "4 Eintritt Verdampfer"), ("E", "Austritt Verdampfer"), ("1", "1 im Zylinder, Beginn Verdichtung"), ("2s", "2s Ende isentrope Verdichtung"),
             ("Z", "im Zylinder, Ende Verdichtung"), ("2", "2 nach dem Druckventil"), ("3", "3 nach dem Verflüssiger"))
    tabellen = {"A3": [[f"{ein['stoff']}, Fall {fall}, {stufenname}: {text(ein['an'])}"]],
                "A5": [[name] + [float(z[n][g]) for g in ("p", "t", "h", "s", "v")] for n, name in namen]}

    def zeile(name, q, ideal):
        ds = [q["1"]["s"] - q["E"]["s"], q["Z"]["s"] - q["1"]["s"], q["2"]["s"] - q["Z"]["s"]]
        return [name] + [float(x) for x in (q["1"]["p"], q["Z"]["p"], q["pi"], q["2"]["t"], q["q0"], q["w"], q["eps"], q["eps"] / ideal["eps"] - 1,
                                            q["lam"], q["qv"], *(round(d, 9) + 0.0 for d in ds))]
    leer = [None] * 14
    ideal = prozesse(ein, "A")[0]
    tabellen["A14"] = [zeile("aktuelle Auswahl", z, ideal)]
    for f, zelle in (("A", "A18"), ("B", "A29")):
        t = [zeile(f"{i}) {text(q['an'])}", q, ideal) for i, q in enumerate(prozesse(ein, f)[1], 1)]
        tabellen[zelle] = t + [leer] * (len(STUFENZEILEN) - len(t))

    # Gegenmaßnahmen: ausgehend von der letzten Stufe wird jeweils nur eine Annahme geändert
    w, an = ein["wert"][fall], ein["stufen"][-1]
    liste = [("Ausgangszustand (letzte Stufe)", {}, {}), ("Druckverlust Saugventil halbiert", {"SV": w["SV"] / 2}, {}),
             ("Druckverlust Druckventil halbiert", {"DV": w["DV"] / 2}, {}), ("schädlicher Raum halbiert", {"eps0": w["eps0"] / 2}, {}),
             ("isentroper Wirkungsgrad + 0,05", {"eta": min(w["eta"] + 0.05, 1)}, {}), ("Druckverlust Verdampfer halbiert", {"V": w["V"] / 2}, {}),
             ("Verflüssigungstemperatur − 5 K", {}, {"tC": ein["tC"] - 5}), ("Verdampfungstemperatur + 3 K", {}, {"t0": ein["t0"] + 3}),
             ("zusätzlich Druckverlust Verflüssiger", {"zusatz": 1}, {})]
    tabellen["A39"] = [[f"Wirkung einzelner Maßnahmen, Fall {fall}"]]
    tabellen["A41"] = [zeile(name, kreislauf({**ein, **temp}, an | ({"C"} if "zusatz" in neu else set()), {**w, **neu}), ideal)
                       if {**ein, **temp}["t0"] < {**ein, **temp}["tC"] - 2 else [name] + leer[1:] for name, neu, temp in liste]
    return tabellen


# ===========================================================================
# 8. Einmal-Modus (geschlossene Excel) und Live-Modus (geöffnete Excel)
# ===========================================================================
def einmal(datei):
    werte = load_workbook(datei, data_only=True)
    lies = lambda blatt: lambda zelle: werte[blatt][zelle].value
    ein = lies_eingaben(lies("Eingabe"), lies("Stufen"))
    ordner = datei.resolve().parent / "Diagramme"
    z, bild = aktuelles_bild(ein, ordner)
    tabellen = ergebnisse(ein, z)
    for t in ("A18", "A29"):
        print("\nFall A" if t == "A18" else "\nFall B")
        for r in tabellen[t]:
            if r[0]:
                print(f"  {r[0]:<30} t2 {r[4]:6.1f} °C   w {r[6]:6.1f} kJ/kg   Leistungszahl {r[7]:.2f}   Liefergrad {r[9]:.2f}")
    print(f"\n{alle_bilder(ein, ordner)} Bilder gespeichert in: {ordner}")

    mappe = load_workbook(datei)
    blatt = mappe["Ergebnisse"]
    for zelle, tabelle in tabellen.items():
        start = blatt[zelle]
        for i, r in enumerate(tabelle):
            for j, w in enumerate(r):
                blatt.cell(start.row + i, start.column + j).value = w
    e = mappe["Eingabe"]
    grafik = ExcelBild(str(bild))
    grafik.width, grafik.height = 900, grafik.height * 900 / grafik.width
    e._images = []
    e.add_image(grafik, BILDZELLE)
    e[STATUSZELLE] = f"Aktualisiert im Einmal-Modus um {time.strftime('%H:%M:%S')}."
    try:
        mappe.save(datei)
        print(f"{datei.name} aktualisiert.")
    except PermissionError:
        print("ACHTUNG: Die Excel ist geöffnet und wurde nicht aktualisiert. Bitte schließen und neu starten.")


class ExcelLive:
    """Verbindung zur geöffneten Excel-Datei"""

    def __init__(self, xw, datei):
        self.xw, self.name = xw, datei.name
        offen = [m for app in xw.apps for m in app.books if m.name.lower() == datei.name.lower()]
        self.mappe = offen[0] if offen else xw.Book(str(datei.resolve()))
        self.eingabe, self.stufen, self.tabelle = (self.mappe.sheets[n] for n in ("Eingabe", "Stufen", "Ergebnisse"))

    def stand(self):
        """Alle Eingaben als Zahlenblock; ändert sich der Block, wird neu gerechnet"""
        return self.eingabe.range("A1:E40").value, self.stufen.range("A1:F12").value

    def zeige(self, bild, tabellen):
        platz = self.eingabe.range(BILDZELLE)
        for alt in list(self.eingabe.pictures):
            alt.delete()
        self.eingabe.pictures.add(str(bild.resolve()), left=platz.left, top=platz.top, width=760)
        for zelle, tabelle in tabellen.items():
            self.tabelle.range(zelle).value = tabelle

    def melde(self, text, farbe=(0, 110, 60)):
        self.eingabe.range(STATUSZELLE).value = text
        self.eingabe.range(STATUSZELLE).font.color = farbe

    def ist_offen(self):
        try:
            return any(m.name == self.name for app in self.xw.apps for m in app.books)
        except Exception:
            return True                      # Excel ist nur beschäftigt, z. B. wird gerade eine Zelle bearbeitet


def aus_block(block):
    """macht aus einem Zahlenblock wieder eine Funktion zelle -> Inhalt"""
    return lambda zelle: block[int(zelle[1:]) - 1]["ABCDEFGH".index(zelle[0])]


def aktualisiere(excel, stand, ordner):
    """Ein Durchlauf im Live-Modus: rechnen, zeichnen, in die offene Excel schreiben"""
    eingabe, stufen = map(aus_block, stand)
    alles = ist_ja(eingabe(ZELLE["alle"]))
    try:
        ein = lies_eingaben(eingabe, stufen)
        z, bild = aktuelles_bild(ein, ordner)
        excel.zeige(bild, ergebnisse(ein, z))
        text = f"Aktualisiert um {time.strftime('%H:%M:%S')}."
        if z["lam"] <= 0:
            text += " Achtung: Liefergrad 0, der Verdichter fördert nichts mehr."
        if alles:
            excel.melde("Speichere alle Bilder, bitte warten ...", (180, 95, 6))
            text = f"{alle_bilder(ein, ordner)} Bilder um {time.strftime('%H:%M:%S')} im Ordner Diagramme gespeichert."
        excel.melde(text)
    except (Eingabefehler, ValueError) as fehler:
        text = "FEHLER: " + (str(fehler) if isinstance(fehler, Eingabefehler) else f"Stoffwerte nicht berechenbar: {fehler}")
        plt.close("all")
        excel.tabelle.range("A3").value = "Eingabe fehlerhaft: Die Werte unten gehören noch zur letzten gültigen Eingabe."
        excel.melde(text, (192, 0, 0))
    if alles:
        excel.eingabe.range(ZELLE["alle"]).value = "nein"
    return text


def live(datei, pause=0.6):
    try:
        import xlwings as xw
    except ImportError:
        raise Eingabefehler("Für den Live-Modus fehlt ein Paket. Bitte einmalig ausführen:  pip install xlwings\n"
                            "        Ohne Live-Modus starten:  python verdichter_diagramme.py --einmal") from None
    try:
        excel = ExcelLive(xw, datei)
    except Exception as fehler:
        raise Eingabefehler('Keine Verbindung zu Excel. Ist die Datei in der "Geschützten Ansicht"? Dann auf "Bearbeitung aktivieren" klicken.\n'
                            f"        Technische Meldung: {fehler}") from None
    print(f"\nLive-Modus: verbunden mit {datei.name}. Dieses Fenster offen lassen.\nBeenden: Excel schließen oder Strg+C.")
    zuletzt = None
    # E1 (Meldung) und "Alle Bilder speichern" setzt das Programm selbst: beim Vergleich weglassen
    ohne_eigene = lambda s: ([r for i, r in enumerate(s[0], 1) if i not in (1, 15)], s[1])
    while True:
        try:
            stand = excel.stand()
            if ohne_eigene(stand) != zuletzt or ist_ja(aus_block(stand[0])(ZELLE["alle"])):
                print(aktualisiere(excel, stand, datei.resolve().parent / "Diagramme"))
                zuletzt = ohne_eigene(stand)
        except PermissionError as fehler:
            print(f"Datei gesperrt, neuer Versuch folgt: {fehler}")
        except Exception as fehler:          # Excel antwortet gerade nicht: gleich noch einmal versuchen
            if not excel.ist_offen():
                print("Excel-Datei wurde geschlossen. Programm beendet.")
                return
            if "-2147418111" not in str(fehler):           # Nummer für "Zelle wird gerade bearbeitet"
                print(f"Neuer Versuch folgt ({type(fehler).__name__}: {fehler})")
        time.sleep(pause)


def main():
    arg = argparse.ArgumentParser(description="Diagramme des idealen und verlustbehafteten Kälteprozesses")
    arg.add_argument("datei", nargs="?", default=HIER / STANDARD_DATEI, type=Path)
    arg.add_argument("--einmal", action="store_true", help="geschlossene Excel: rechnen und alle Bilder speichern")
    arg = arg.parse_args()
    if not arg.datei.exists():
        raise Eingabefehler(f"Datei nicht gefunden: {arg.datei}")
    if arg.einmal:
        einmal(arg.datei)
    else:
        try:
            live(arg.datei)
        except KeyboardInterrupt:
            print("\nBeendet.")


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    try:
        main()
    except Eingabefehler as fehler:
        print(f"\nFEHLER: {fehler}")
        sys.exit(1)
