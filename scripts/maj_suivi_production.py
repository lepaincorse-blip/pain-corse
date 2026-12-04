# -*- coding: utf-8 -*-
"""
Met a jour le fichier SUIVI PRODUCTION chaque jour a partir du dernier
fichier commande_production_*.xlsx trouve dans le dossier source.

Pour chaque fichier commande, ajoute (ou remplace si deja present) une feuille
nommee d'apres la date du fichier, avec les deux onglets de la commande.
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

    dst_wb.save(target)
    log.info("Suivi mis a jour: %s", target)
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception:
        log.exception("Echec de la mise a jour")
        sys.exit(1)
