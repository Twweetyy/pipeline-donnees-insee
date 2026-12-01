"""Onglet « QPV » : population de Roubaix en quartiers prioritaires de la politique de la ville (2024-2030).

Valeurs figées lues dans dictionnaires/qpv_roubaix.yml (Insee, population de référence au 01/01/2020,
et fiches SIG Ville de l'ANCT) : aucune donnée à déposer dans le portail.
La part de la population en QPV est une formule (population en QPV / population municipale) ;
le bloc Démographie de l'Accueil pointe vers ces cellules (voir CELLULES).
Périmètre Roubaix seulement : la MEL n'a pas d'onglet QPV.
"""
from pathlib import Path

import yaml
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

NOM_ONGLET = "QPV"
CHEMIN_DEFAUT = Path(__file__).resolve().parent.parent / "dictionnaires" / "qpv_roubaix.yml"
BLEU, GRIS, BLANC, BLEU_DEMO, BLEU_CLAIR = "1F4E78", "595959", "FFFFFF", "2E75B6", "DEEAF6"

# Cellules des chiffres clés de la commune, reprises par l'Accueil
CELLULES = {"population": "E6", "population_qpv": "E7", "part_qpv": "E8"}

COLONNES_QPV = [
    ("Code QPV", 12), ("Nom du quartier prioritaire", 46), ("Communes concernées", 26),
    ("Population municipale du QPV (toutes communes)", 16), ("Surface (ha)", 10),
    ("Taux de pauvreté (seuil de 60 %)", 13), ("Part des 16-25 ans ni scolarisés ni en emploi", 15),
    ("Part de familles monoparentales", 14), ("Fiche SIG Ville", 40),
]


def charger_qpv(chemin=None) -> dict | None:
    chemin = Path(chemin) if chemin else CHEMIN_DEFAUT
    if not chemin.exists():
        return None
    with open(chemin, encoding="utf-8") as fichier:
        return yaml.safe_load(fichier)


def _bandeau(ws, ligne: int, texte: str, couleur: str = BLEU_DEMO) -> None:
    ws.merge_cells(f"B{ligne}:J{ligne}")
    cellule = ws[f"B{ligne}"]
    cellule.value = texte
    cellule.font = Font(bold=True, size=12, color=BLANC)
    cellule.alignment = Alignment(vertical="center")
    for c in ws[f"B{ligne}:J{ligne}"][0]:
        c.fill = PatternFill("solid", fgColor=couleur)
    ws.row_dimensions[ligne].height = 22


def _lien(cellule, texte: str | None, url: str) -> None:
    """Lien cliquable. texte None : l'adresse est affichée en clair (Excel refuse d'ouvrir
    certains sites, comme SIG Ville, depuis un clic ; l'adresse se copie alors dans le navigateur)."""
    cellule.value = texte or url
    cellule.hyperlink = url
    cellule.font = Font(size=9, color="0563C1", underline="single")


def ajouter_onglet_qpv(workbook, chemin=None, apres: str | None = None) -> str | None:
    """Crée (ou recrée) l'onglet « QPV », placé après l'onglet `apres` s'il existe, sinon à la fin.

    Renvoie le nom de l'onglet, ou None si le fichier de données est absent.
    """
    donnees = charger_qpv(chemin)
    if not donnees:
        return None
    if NOM_ONGLET in workbook.sheetnames:
        del workbook[NOM_ONGLET]
    position = workbook.sheetnames.index(apres) + 1 if apres in workbook.sheetnames else len(workbook.sheetnames)
    ws = workbook.create_sheet(NOM_ONGLET, position)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    for i, (_, largeur) in enumerate(COLONNES_QPV):
        ws.column_dimensions[chr(ord("B") + i)].width = largeur

    commune, insee = donnees["commune"], donnees["source_insee"]
    ws.merge_cells("B2:J2")
    ws["B2"].value = f"Population en quartiers prioritaires (QPV 2024-2030) · {commune['nom']}"
    ws["B2"].font = Font(bold=True, size=18, color=BLEU)
    ws.row_dimensions[2].height = 30
    ws.merge_cells("B3:J3")
    ws["B3"].value = (
        "Quartiers prioritaires de la politique de la ville (QPV) en vigueur de 2024 à 2030. "
        f"Populations municipales de référence au {commune['date_reference']} (Insee), "
        "indicateurs des quartiers issus des fiches SIG Ville (ANCT). Valeurs figées, hors fichiers déposés."
    )
    ws["B3"].font = Font(size=10, color=GRIS)
    ws["B3"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[3].height = 32

    # Chiffres clés de la commune
    _bandeau(ws, 5, f"{commune['nom']} (code Insee {commune['code_insee']})")
    filet = Border(bottom=Side(style="hair", color="BFBFBF"))
    lignes = [
        ("population", f"Population municipale (au {commune['date_reference']})",
         commune["population_municipale"], "#,##0", ("Insee", insee["lien"])),
        ("population_qpv", "Population municipale résidant en QPV 2024-2030",
         commune["population_municipale_qpv"], "#,##0", (None, commune["fiche_sig"])),
        ("part_qpv", "Part de la population municipale vivant en quartier prioritaire",
         f"={CELLULES['population_qpv']}/{CELLULES['population']}", "0.0 %", ("Calcul", None)),
    ]
    for cle, libelle, valeur, fmt, (source, url) in lignes:
        ligne = int(CELLULES[cle][1:])
        ws.merge_cells(f"B{ligne}:D{ligne}")
        ws.merge_cells(f"F{ligne}:J{ligne}")
        a, b = ws[f"B{ligne}"], ws[CELLULES[cle]]
        a.value, a.font, a.alignment = libelle, Font(size=11), Alignment(vertical="center", wrap_text=True)
        b.value, b.number_format = valeur, fmt
        b.font = Font(bold=True, size=13, color=BLEU_DEMO)
        b.alignment = Alignment(horizontal="right", vertical="center")
        for c in ws[f"B{ligne}:J{ligne}"][0]:
            c.border = filet
        d = ws[f"F{ligne}"]
        if url:
            _lien(d, source, url)
        else:
            d.value = "population en QPV / population municipale"
            d.font = Font(size=9, color=GRIS)
        d.alignment = Alignment(vertical="center", indent=1)
        ws.row_dimensions[ligne].height = 22

    # Détail des quartiers
    _bandeau(ws, 10, f"Les {len(donnees['qpv'])} quartiers prioritaires 2024-2030 touchant {commune['nom']}")
    for i, (entete, _) in enumerate(COLONNES_QPV):
        c = ws.cell(row=11, column=2 + i, value=entete)
        c.font = Font(bold=True, size=9, color=BLEU)
        c.fill = PatternFill("solid", fgColor=BLEU_CLAIR)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[11].height = 42
    for k, q in enumerate(donnees["qpv"]):
        ligne = 12 + k
        valeurs = [
            (q["code"], None), (q["nom"], None), (q["communes"], None),
            (q["population_municipale"], "#,##0"), (q["surface_ha"], "#,##0"),
            (q["taux_pauvrete_pct"] / 100, "0.0 %"), (q["part_16_25_ni_scol_ni_emploi_pct"] / 100, "0.0 %"),
            (q["part_familles_monoparentales_pct"] / 100, "0.0 %"),
        ]
        for i, (valeur, fmt) in enumerate(valeurs):
            c = ws.cell(row=ligne, column=2 + i, value=valeur)
            c.font = Font(size=10)
            c.alignment = Alignment(wrap_text=True, vertical="center")
            c.border = filet
            if fmt:
                c.number_format = fmt
        lien = ws.cell(row=ligne, column=2 + len(valeurs))
        _lien(lien, None, q["fiche_sig"])
        lien.border = filet
        lien.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[ligne].height = 32

    # Notes
    r = 13 + len(donnees["qpv"])
    _bandeau(ws, r, "À savoir", GRIS)
    notes = [
        "La population des quartiers couvre tout le QPV, y compris ses parties à Croix, Hem, Lys-lez-Lannoy, "
        f"Tourcoing ou Wattrelos : leur somme n'est pas la population de {commune['nom']} en QPV "
        f"({format(commune['population_municipale_qpv'], ',').replace(',', ' ')} habitants), "
        "et la part de chaque commune n'est pas publiée par quartier.",
        f"Source de la population communale en QPV : {insee['titre']}. {insee['precision']}",
        "Ces chiffres ne suivent pas le recensement des autres onglets (population de référence 2020) : "
        "à mettre à jour à la main dans dictionnaires/qpv_roubaix.yml si une nouvelle population de référence paraît.",
    ]
    for i, note in enumerate(notes, start=1):
        ws.merge_cells(f"B{r + i}:J{r + i}")
        c = ws[f"B{r + i}"]
        c.value = "• " + note
        c.font = Font(size=9)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r + i].height = 28
    _lien(ws[f"B{r + len(notes) + 1}"], "Publication Insee : Population communale en QPV", insee["lien"])
    return NOM_ONGLET
