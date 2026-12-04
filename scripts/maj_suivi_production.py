# -*- coding: utf-8 -*-
"""
Met a jour le fichier SUIVI PRODUCTION chaque jour a partir du dernier
fichier commande_production_*.xlsx trouve dans le dossier source.

Pour chaque fichier commande, ajoute (ou remplace si deja present) dans le suivi :
  - la copie de la feuille "Commande article" (trace) ;
  - une feuille "PERTES JJ-MM-AAAA" : base, taux de perte, unites perdues,
    prix unitaire et montant de la perte par article ;
  - une feuille "PROD JJ-MM-AAAA" : quantite a produire par article.
Les prix unitaires viennent de prix_unitaires.csv (dans le dossier source),
colonnes Article;Prix (separateur ;, virgule ou point decimal). Sans ce
fichier, le montant reste vide et seules les unites sont calculees.
Les feuilles existantes du suivi ne sont jamais modifiees.

Usage (Windows) :
    python maj_suivi_production.py "C:\\Users\\Gestion\\Desktop\\COMMANDES" "C:\\Users\\Gestion\\Desktop\\SUIVI PRODUCTION AVRIL 2023.xlsx"
"""
import copy as _copy
import glob
import os
import re
import sys
import datetime
import logging

import openpyxl

LOG_DIR = os.path.dirname(os.path.abspath(__file__))
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    handlers=[
        logging.FileHandler(os.path.join(LOG_DIR, "maj_suivi_production.log"), encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
log = logging.getLogger("suivi")


def latest_commande(source_dir):
    files = glob.glob(os.path.join(source_dir, "commande_production_*.xlsx"))
    if not files:
        raise FileNotFoundError("Aucun commande_production_*.xlsx dans " + source_dir)
    return max(files, key=os.path.getmtime)


def sheet_name_for(path):
    m = re.search(r"(\d{4})-(\d{2})-(\d{2})", os.path.basename(path))
    if m:
        d = datetime.date(*map(int, m.groups()))
    else:
        d = datetime.date.fromtimestamp(os.path.getmtime(path))
    return d.strftime("%d-%m-%Y")


def load_prix(source_dir):
    path = os.path.join(source_dir, "prix_unitaires.csv")
    prix = {}
    if not os.path.exists(path):
        log.warning("prix_unitaires.csv absent: montants non calcules")
        return prix
    with open(path, encoding="utf-8-sig") as f:
        for line in f:
            parts = [x.strip() for x in re.split(r"[;,]", line.strip())]
            if len(parts) >= 2 and parts[0].upper() != "ARTICLE":
                try:
                    prix[parts[0].upper()] = float(parts[1].replace(",", "."))
                except ValueError:
                    log.warning("Prix illisible ignore: %s", line.strip())
    return prix


def read_commande(src_wb):
    ws = src_wb["Commande article"]
    rows = []
    for r in ws.iter_rows(min_row=1, values_only=True):
        if r[0] in (None, "TOTAL") or not isinstance(r[1], (int, float)):
            continue
        if r[0] == "Article":
            continue
        rows.append(r[:4])
    return rows


def write_pertes_prod(dst_wb, name, rows, prix):
    pn = f"PERTES {name}"[:31]
    pd = f"PROD {name}"[:31]
    for n in (pn, pd):
        if n in dst_wb.sheetnames:
            del dst_wb[n]
    wp = dst_wb.create_sheet(pn)
    wp.append(["Article", "Base livree", "Taux de perte", "Unites perdues", "Prix unitaire", "Montant perte"])
    total = 0.0
    for art, base, taux, prod in rows:
        unites = round(base * taux, 2)
        p = prix.get(str(art).upper())
        montant = round(unites * p, 2) if p is not None else None
        if montant is not None:
            total += montant
        wp.append([art, base, taux, unites, p, montant])
    wp.append(["TOTAL", None, None, None, None, round(total, 2) if prix else None])
    wp.column_dimensions["A"].width = 32
    for col in "BCDEF":
        wp.column_dimensions[col].width = 16

    wq = dst_wb.create_sheet(pd)
    wq.append(["Article", "A produire"])
    for art, base, taux, prod in rows:
        wq.append([art, prod])
    wq.append(["TOTAL", sum(r[3] for r in rows)])
    wq.column_dimensions["A"].width = 32
    wq.column_dimensions["B"].width = 14


def copy_sheet(src_ws, dst_wb, name):
    if name in dst_wb.sheetnames:
        del dst_wb[name]
    dst = dst_wb.create_sheet(name)
    for row in src_ws.iter_rows():
        for c in row:
            if c.value is None:
                continue
            n = dst.cell(row=c.row, column=c.column, value=c.value)
            if c.has_style:
                n.font = _copy.copy(c.font)
                n.fill = _copy.copy(c.fill)
                n.border = _copy.copy(c.border)
                n.alignment = _copy.copy(c.alignment)
                n.number_format = c.number_format
    for k, dim in src_ws.column_dimensions.items():
        dst.column_dimensions[k].width = dim.width
    return dst


def main():
    if len(sys.argv) != 3:
        print(__doc__)
        return 2
    source_dir, target = sys.argv[1], sys.argv[2]
    src_path = latest_commande(source_dir)
    name = sheet_name_for(src_path)
    log.info("Source: %s -> feuille '%s'", src_path, name)

    src_wb = openpyxl.load_workbook(src_path)
    if os.path.exists(target):
        dst_wb = openpyxl.load_workbook(target)
    else:
        dst_wb = openpyxl.Workbook()
        dst_wb.remove(dst_wb.active)
        log.info("Fichier suivi absent, creation: %s", target)

    for ws in src_wb.worksheets:
        copy_sheet(ws, dst_wb, f"{name} {ws.title}"[:31])

    prix = load_prix(source_dir)
    write_pertes_prod(dst_wb, name, read_commande(src_wb), prix)

    dst_wb.save(target)
    log.info("Suivi mis a jour: %s", target)
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception:
        log.exception("Echec de la mise a jour")
        sys.exit(1)
