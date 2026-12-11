"""Financement de projet d'une centrale solaire de 50 MWc.

Produit :
- sorties/modele_financement.xlsx : modèle Excel en formules (Hypothèses -> Modèle -> Résultats),
  modifiable : changer une hypothèse recalcule tout dans Excel ;
- sorties/*.png : flux, DSCR, sensibilités (tornade) ;
- le même calcul en Python, qui sert de contrôle du modèle Excel.
"""
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

SORTIES = Path(__file__).parent / "sorties"
SORTIES.mkdir(exist_ok=True)
BLEU, VERT, GRIS = "#1F5A8C", "#2E8B57", "#9AA5B1"
plt.rcParams.update({"font.family": "Calibri", "font.size": 10, "axes.spines.top": False, "axes.spines.right": False})

# (clé, libellé, valeur, format Excel)
HYP = [
    ("puissance", "Puissance installée (MWc)", 50, "0"),
    ("productible", "Productible P50 (kWh/kWc/an)", 1350, "0"),
    ("degradation", "Dégradation des panneaux (/an)", 0.004, "0.0%"),
    ("prix", "Prix de vente année 1 (€/MWh)", 60, "0.0"),
    ("index_prix", "Indexation du prix (/an)", 0.01, "0.0%"),
    ("capex_unit", "Investissement (€/MWc)", 650_000, "#,##0"),
    ("opex_unit", "Charges d'exploitation (€/MWc/an)", 18_000, "#,##0"),
    ("index_opex", "Indexation des charges (/an)", 0.02, "0.0%"),
    ("duree", "Durée d'exploitation (ans)", 30, "0"),
    ("gearing", "Part financée par la dette", 0.75, "0%"),
    ("taux", "Taux de la dette", 0.045, "0.00%"),
    ("duree_dette", "Durée de la dette (ans)", 18, "0"),
    ("is", "Impôt sur les sociétés", 0.25, "0%"),
    ("duree_amort", "Durée d'amortissement (ans)", 20, "0"),
    ("cmpc", "Taux d'actualisation (CMPC)", 0.055, "0.0%"),
    ("coef_prod", "Coefficient de production (100 % = P50)", 1.0, "0%"),
]
BASE = {k: v for k, _, v, _ in HYP}


# ---------- 1. Le calcul en Python ----------
def irr(flux):
    """TRI par dichotomie : le taux qui annule la VAN (les flux changent de signe une fois)."""
    lo, hi = -0.99, 1.0
    for _ in range(200):
        mid = (lo + hi) / 2
        van = sum(f / (1 + mid) ** t for t, f in enumerate(flux))
        lo, hi = (mid, hi) if van > 0 else (lo, mid)
    return mid


def modele(h):
    n = int(h["duree"])
    an = np.arange(1, n + 1)
    capex = h["puissance"] * h["capex_unit"]
    dette0 = capex * h["gearing"]
    prod = h["puissance"] * h["productible"] * h["coef_prod"] * (1 - h["degradation"]) ** (an - 1)
    ca = prod * h["prix"] * (1 + h["index_prix"]) ** (an - 1)
    opex = h["puissance"] * h["opex_unit"] * (1 + h["index_opex"]) ** (an - 1)
    ebitda = ca - opex
    amort = np.where(an <= h["duree_amort"], capex / h["duree_amort"], 0)
    # Dette amortissable à annuités constantes (comme PMT/IPMT/PPMT d'Excel)
    r, d = h["taux"], int(h["duree_dette"])
    annuite = dette0 * r / (1 - (1 + r) ** -d)
    interets, principal, solde = np.zeros(n), np.zeros(n), dette0
    for i in range(min(d, n)):
        interets[i] = solde * r
        principal[i] = annuite - interets[i]
        solde -= principal[i]
    # ponytail: pas de report des déficits ni de compte de réserve (DSRA) ; à ajouter pour un modèle de banque
    impot = np.maximum(0, (ebitda - amort - interets) * h["is"])
    cfads = ebitda - impot
    service = interets + principal
    flux_action = np.concatenate([[-capex * (1 - h["gearing"])], cfads - service])
    impot_sans_dette = np.maximum(0, (ebitda - amort) * h["is"])
    flux_projet = np.concatenate([[-capex], ebitda - impot_sans_dette])
    act = (1 + h["cmpc"]) ** -an
    dscr = cfads[:d] / service[:d]
    return {
        "an": an, "prod": prod, "ca": ca, "ebitda": ebitda, "cfads": cfads, "service": service,
        "dscr": dscr, "flux_projet": flux_projet, "flux_action": flux_action,
        "tri_projet": irr(flux_projet), "tri_action": irr(flux_action),
        "van_projet": flux_projet[0] + (flux_projet[1:] * act).sum(),
        "dscr_min": dscr.min(), "dscr_moy": dscr.mean(),
        "lcoe": (capex + (opex * act).sum()) / (prod * act).sum(),
        "capex": capex, "dette": dette0,
    }


# ---------- 2. Le modèle Excel en formules ----------
def ecrire_excel(chemin):
    wb = Workbook()
    hs = wb.active
    hs.title = "Hypotheses"
    hs["A1"] = "Hypothèses : seules les cellules en jaune se modifient"
    hs["A1"].font = Font(bold=True, size=13)
    ref = {}
    jaune = PatternFill("solid", fgColor="FFF2CC")
    for i, (k, lib, v, fmt) in enumerate(HYP, start=3):
        hs.cell(i, 1, lib)
        c = hs.cell(i, 2, v)
        c.number_format, c.fill = fmt, jaune
        ref[k] = f"Hypotheses!$B${i}"
    hs.column_dimensions["A"].width = 44
    hs.column_dimensions["B"].width = 14

    ms = wb.create_sheet("Modele")
    n = BASE["duree"]
    lignes = ["Année", "Production (MWh)", "Prix (€/MWh)", "Chiffre d'affaires", "Charges d'exploitation",
              "EBITDA", "Amortissements", "Dette en début d'année", "Intérêts", "Remboursement du capital",
              "Dette en fin d'année", "Résultat imposable", "Impôt", "CFADS (flux disponible pour la dette)",
              "Service de la dette", "DSCR", "Flux de l'actionnaire", "Impôt sans dette", "Flux du projet"]
    for r, lib in enumerate(lignes, start=1):
        ms.cell(r, 1, lib).font = Font(bold=r in (1, 6, 14, 16, 17, 19))
    ms.column_dimensions["A"].width = 38
    capex = f"{ref['puissance']}*{ref['capex_unit']}"
    dette0 = f"{capex}*{ref['gearing']}"
    ms["B1"] = 0
    ms["B17"] = f"=-{capex}*(1-{ref['gearing']})"
    ms["B19"] = f"=-{capex}"
    for y in range(1, n + 1):
        c = get_column_letter(y + 2)
        p = get_column_letter(y + 1)
        a = f"{c}$1"
        f = {
            1: y,
            2: f"={ref['puissance']}*{ref['productible']}*{ref['coef_prod']}*(1-{ref['degradation']})^({a}-1)",
            3: f"={ref['prix']}*(1+{ref['index_prix']})^({a}-1)",
            4: f"={c}2*{c}3",
            5: f"=-{ref['puissance']}*{ref['opex_unit']}*(1+{ref['index_opex']})^({a}-1)",
            6: f"={c}4+{c}5",
            7: f"=-IF({a}<={ref['duree_amort']},{capex}/{ref['duree_amort']},0)",
            8: f"={dette0}" if y == 1 else f"={p}11",
            9: f"=IF({a}<={ref['duree_dette']},IPMT({ref['taux']},{a},{ref['duree_dette']},{dette0}),0)",
            10: f"=IF({a}<={ref['duree_dette']},PPMT({ref['taux']},{a},{ref['duree_dette']},{dette0}),0)",
            11: f"={c}8+{c}10",
            12: f"={c}6+{c}7+{c}9",
            13: f"=-MAX(0,{c}12*{ref['is']})",
            14: f"={c}6+{c}13",
            15: f"=-({c}9+{c}10)",
            16: f'=IF({c}15>0,{c}14/{c}15,"")',
            17: f"={c}14-{c}15",
            18: f"=-MAX(0,({c}6+{c}7)*{ref['is']})",
            19: f"={c}6+{c}18",
        }
        for r, v in f.items():
            cell = ms.cell(r, y + 2, v)
            cell.number_format = "0.00" if r == 16 else ("0" if r == 1 else "#,##0")
        ms.column_dimensions[c].width = 12
    der = get_column_letter(n + 2)
    rs = wb.create_sheet("Resultats", 0)
    rs["A1"] = "Centrale solaire de 50 MWc : résultats (calculés par Excel)"
    rs["A1"].font = Font(bold=True, size=13)
    res = [
        ("TRI du projet", f"=IRR(Modele!B19:{der}19)", "0.00%"),
        ("TRI de l'actionnaire", f"=IRR(Modele!B17:{der}17)", "0.00%"),
        ("VAN du projet au CMPC (€)", f"=NPV({ref['cmpc']},Modele!C19:{der}19)+Modele!B19", "#,##0"),
        ("DSCR minimum", f"=MIN(Modele!C16:{der}16)", "0.00"),
        ("DSCR moyen", f"=AVERAGE(Modele!C16:{der}16)", "0.00"),
        ("LCOE (€/MWh)", f"=({capex}-NPV({ref['cmpc']},Modele!C5:{der}5))/NPV({ref['cmpc']},Modele!C2:{der}2)", "0.0"),
        ("Investissement (€)", f"={capex}", "#,##0"),
        ("Dette levée (€)", f"={dette0}", "#,##0"),
    ]
    for i, (lib, fo, fmt) in enumerate(res, start=3):
        rs.cell(i, 1, lib)
        rs.cell(i, 2, fo).number_format = fmt
    rs.column_dimensions["A"].width = 32
    rs.column_dimensions["B"].width = 16
    rs["A12"] = "Règle des banques : DSCR minimum ≥ 1,20 pour un actif solaire sous contrat."
    wb.save(chemin)


# ---------- 3. Sensibilités et graphiques ----------
def sensibilites():
    base = modele(BASE)["tri_action"]
    chocs = [
        ("Prix −10 % / +10 %", "prix", 0.9, 1.1),
        ("Production P90 (−7 %) / +5 %", "coef_prod", 0.93, 1.05),
        ("Investissement +10 % / −10 %", "capex_unit", 1.1, 0.9),
        ("Taux de la dette +1 pt / −1 pt", "taux", None, None),
        ("Charges +15 % / −15 %", "opex_unit", 1.15, 0.85),
    ]
    out = []
    for lib, k, bas, haut in chocs:
        if k == "taux":
            v_bas, v_haut = BASE[k] + 0.01, BASE[k] - 0.01
        else:
            v_bas, v_haut = BASE[k] * bas, BASE[k] * haut
        tb = modele({**BASE, k: v_bas})["tri_action"]
        th = modele({**BASE, k: v_haut})["tri_action"]
        out.append((lib, tb - base, th - base))
    return base, sorted(out, key=lambda x: abs(x[1]) + abs(x[2]))


def graphiques(m):
    fig, ax = plt.subplots(figsize=(8, 3.6))
    ax.bar(m["an"], m["cfads"] / 1e6, color=BLEU, label="CFADS")
    ax.plot(m["an"][: len(m["dscr"])], m["service"][: len(m["dscr"])] / 1e6, color="black", lw=1.5, label="Service de la dette")
    ax.set(xlabel="Année", ylabel="M€", title="Flux disponible et service de la dette")
    ax.legend(frameon=False)
    fig.tight_layout(); fig.savefig(SORTIES / "1_flux_dette.png", dpi=300); plt.close(fig)

    fig, ax = plt.subplots(figsize=(8, 3.2))
    ax.plot(np.arange(1, len(m["dscr"]) + 1), m["dscr"], color=BLEU, marker="o", ms=3)
    ax.axhline(1.20, color="firebrick", ls="--", lw=1)
    ax.text(1, 1.21, "seuil bancaire 1,20", color="firebrick", fontsize=9)
    ax.set(xlabel="Année", ylabel="DSCR", title="Couverture du service de la dette (DSCR)")
    fig.tight_layout(); fig.savefig(SORTIES / "2_dscr.png", dpi=300); plt.close(fig)

    base, sens = sensibilites()
    fig, ax = plt.subplots(figsize=(8, 3.4))
    for i, (lib, b, h) in enumerate(sens):
        ax.barh(i, b * 100, color=GRIS)
        ax.barh(i, h * 100, color=VERT)
    ax.set_yticks(range(len(sens)), [s[0] for s in sens])
    ax.axvline(0, color="black", lw=0.8)
    ax.set(xlabel="Écart de TRI actionnaire (points)", title=f"Sensibilités du TRI actionnaire (base {base:.1%})")
    fig.tight_layout(); fig.savefig(SORTIES / "3_tornade.png", dpi=300); plt.close(fig)
    return sens


if __name__ == "__main__":
    m = modele(BASE)
    ecrire_excel(SORTIES / "modele_financement.xlsx")
    sens = graphiques(m)
    # Contrôles : une erreur de logique doit casser le script
    assert abs(m["dette"] - 24_375_000) < 1
    assert m["tri_action"] > m["tri_projet"], "l'effet de levier doit relever le TRI actionnaire"
    assert abs(irr([-100, 110]) - 0.10) < 1e-9
    print(f"Investissement {m['capex']/1e6:.1f} M€, dette {m['dette']/1e6:.2f} M€")
    print(f"TRI projet {m['tri_projet']:.2%}, TRI actionnaire {m['tri_action']:.2%}, VAN {m['van_projet']/1e6:.2f} M€")
    print(f"DSCR min {m['dscr_min']:.2f}, moyen {m['dscr_moy']:.2f}, LCOE {m['lcoe']:.1f} €/MWh")
    for lib, b, h in sens:
        print(f"  {lib}: {b*100:+.2f} / {h*100:+.2f} pt")
