#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
generate_tarif.py — Génère tarif.json à partir du fichier maître TarifVinom_Master.xlsx

Le fichier maître a une feuille "Tarif" entièrement structurée (1 ligne = 1 référence),
avec des colonnes nommées explicites. Le script lit ces colonnes directement —
plus aucune heuristique ni matching nécessaire, tout est dans le fichier.

Usage :
    python scripts/generate_tarif.py --excel data/TarifVinom_Master.xlsx --output tarif.json

Colonnes attendues dans la feuille "Tarif" :
    Code_Vinistoria, Statut, Region, Sous_region, Couleur, Appellation,
    Cuvee, Domaine, Label, Millesime, Contenance_cl, Tarif_HT, Stock,
    Arrivage_prevu, Exclusivite, Date_ajout, Notes_internes, Pepite

Conçu pour tourner en CI (GitHub Actions) sans supervision :
- codes de sortie explicites (0 = OK, != 0 = échec)
- garde-fou : refuse de publier un catalogue manifestement cassé.
"""

import argparse
import json
import re
import sys
from datetime import date, datetime

import openpyxl


# ===================================================================
# Constantes métier
# ===================================================================

REGION_ORDER = [
    "Île-de-France", "Jura", "Alsace", "Bordeaux", "Beaujolais",
    "Bourgogne", "Rhône", "Loire", "Provence-Corse", "Occitanie",
    "Reste du Monde", "Bulles", "Spiritueux",
]

# Colonnes attendues (nom -> on les retrouve par leur intitulé, pas par position,
# pour rester robuste si l'ordre change un jour)
COLONNES = [
    "Code_Vinistoria", "Statut", "Region", "Sous_region", "Couleur",
    "Appellation", "Cuvee", "Domaine", "Label", "Millesime",
    "Contenance_cl", "Tarif_HT", "Stock", "Arrivage_prevu",
    "Exclusivite", "Date_ajout", "Notes_internes", "Pepite",
]

# Normalisation des couleurs vers les clés utilisées par la page web
COULEUR_NORM = {
    "rouge": "rouge", "rge": "rouge",
    "blanc": "blanc", "blc": "blanc",
    "rosé": "rose", "rose": "rose", "ros": "rose",
    "bulles": "bulles", "pet": "bulles",
    "spiritueux": "spiritueux", "spi": "spiritueux",
}

# Garde-fou : on refuse de publier si trop peu de références (Excel cassé / mauvaise feuille)
# Le catalogue compte ~500 références ; en dessous de 400, on suspecte un problème.
MIN_REFERENCES = 400

# Durée maximale d'affichage du badge "Nouveau" (consigne Olivier : 2 mois max).
# Le badge tombe automatiquement passé ce délai, calculé depuis Date_ajout.
# L'Excel peut conserver Statut=Nouveau : c'est ce script qui décide de l'afficher.
NOUVEAU_DUREE_JOURS = 60

# Édito par défaut selon la saison (utilisé quand le Master n'a pas d'onglet Edito rempli)
EDITOS_SAISON = {
    "hiver": ("Les soirées rallongent et les assiettes se font plus généreuses : c'est la saison des rouges "
              "qui ont du corps, des blancs de garde qui tiennent tête au gibier et aux fromages, et des bulles "
              "qu'on prépare pour les fêtes. Retrouvez dans ce tarif notre sélection d'hiver et nos nouvelles "
              "références. Bonnes dégustations au coin du feu."),
    "printemps": ("À l'approche des beaux jours, votre carte des vins retrouve naturellement des allures "
                  "ensoleillées. C'est la saison idéale pour redécouvrir nos rosés de Provence, nos Chablis frais "
                  "et minéraux, et l'ensemble de notre sélection actuelle. Bonne lecture et bonnes dégustations."),
    "ete": ("Terrasses pleines et apéritifs qui s'étirent : place aux rosés, aux blancs vifs et aux rouges "
            "légers à servir frais. Toute notre sélection d'été est dans ce tarif. Bonnes dégustations."),
    "automne": ("Vendanges rentrées, cartes renouvelées : l'automne est le moment des nouveaux millésimes, des "
                "rouges de caractère et des accords de saison. Bonne lecture et bonnes dégustations."),
}


def edito_saison(d=None):
    m = (d or date.today()).month
    return EDITOS_SAISON["hiver" if m in (12, 1, 2) else "printemps" if m in (3, 4, 5) else "ete" if m in (6, 7, 8) else "automne"]


EDITO_DEFAUT = edito_saison()


# ===================================================================
# Utilitaires
# ===================================================================

def log(msg):
    print(f"[generate_tarif] {msg}", flush=True)


def fail(msg, code=1):
    print(f"[generate_tarif] ERREUR : {msg}", file=sys.stderr, flush=True)
    sys.exit(code)


def cell_str(v):
    """Renvoie une chaîne propre depuis une cellule (gère None, nombres, espaces)."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def parse_date(v):
    """Convertit une cellule Date_ajout en objet date (ou None si vide/illisible).
    Gère les vrais types date/datetime d'Excel et les chaînes (ISO ou JJ/MM/AAAA)."""
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = str(v).strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    try:
        return date.fromisoformat(s[:10])
    except Exception:
        return None


def deduce_couleur(couleur_brute, region, cuvee, appellation):
    """La colonne Couleur fait foi. Si vide, on déduit a minima par région
    (Bulles/Spiritueux) puis par quelques mots-clés simples."""
    c = (couleur_brute or "").strip().lower()
    if c in COULEUR_NORM:
        return COULEUR_NORM[c]

    if region == "Bulles":
        return "bulles"
    if region == "Spiritueux":
        return "spiritueux"

    txt = f" {cuvee.lower()} {appellation.lower()} "
    if any(k in txt for k in ["rosé", " rose ", " gris "]):
        return "rose"
    if any(k in txt for k in ["chardonnay", "sauvignon", "chenin", "viognier",
                              "riesling", "blanc", "aligoté", "muscat",
                              "gewurtz", "savagnin", "pinot gris", "moelleux"]):
        return "blanc"
    if any(k in txt for k in ["pinot noir", "merlot", "cabernet", "gamay",
                              "syrah", "malbec", "rouge", " noir", "grenache"]):
        return "rouge"
    # défaut neutre : rouge (dominante du catalogue)
    return "rouge"


def label_tags(label):
    """Convertit le libellé de label en étiquettes filtrables.
    DEMETER = BIODYNAMIE (consigne métier)."""
    if not label:
        return []
    tags, l = [], label.strip().lower()
    if "bio" in l:
        tags.append("biodynamie" if ("demeter" in l or "biodynam" in l) else "bio")
    if ("demeter" in l or "biodynamie" in l) and "biodynamie" not in tags:
        tags.append("biodynamie")
    if "no so2" in l or "nature" in l or "sans sulfites" in l:
        tags.append("sans_so2")
    if "hve" in l:
        tags.append("hve")
    if "vegan" in l:
        tags.append("vegan")
    if "régénérative" in l:
        tags.append("regen")
    return tags


def format_from_contenance(contenance):
    """Déduit le tag format + libellé depuis la contenance en cl."""
    c = (contenance or "").strip().replace(",", ".")
    try:
        val = float(c)
    except ValueError:
        return "standard", "75cl"
    if val >= 1000:
        return "bib", f"BIB {int(val/100)}L"
    if val == 500:
        return "bib", "BIB 5L"
    if val == 300:
        return "jeroboam", "300cl"
    if val == 150:
        return "magnum", "150cl"
    if val == 37.5:
        return "demi", "37,5cl"
    if val == 70:
        return "standard", "70cl"
    return "standard", "75cl"


# ===================================================================
# Lecture du fichier maître
# ===================================================================

def read_master(path):
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception as e:
        fail(f"impossible d'ouvrir le fichier Excel : {e}")

    if "Tarif" not in wb.sheetnames:
        fail(f"feuille 'Tarif' absente. Feuilles trouvées : {wb.sheetnames}")

    ws = wb["Tarif"]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        fail("la feuille 'Tarif' est vide.")

    headers = [cell_str(h) for h in rows[0]]
    # Index des colonnes par nom (robuste au changement d'ordre)
    idx = {}
    for col in COLONNES:
        if col in headers:
            idx[col] = headers.index(col)
    manquantes = [c for c in ("Region", "Cuvee", "Tarif_HT") if c not in idx]
    if manquantes:
        fail(f"colonnes essentielles manquantes : {manquantes}. "
             f"En-têtes trouvés : {headers}")

    def get(row, col):
        i = idx.get(col)
        return cell_str(row[i]) if i is not None and i < len(row) else ""

    def get_raw(row, col):
        i = idx.get(col)
        return row[i] if i is not None and i < len(row) else None

    # Lire l'édito depuis la feuille Edito si présente
    edito = EDITO_DEFAUT
    edition_label = ""
    if "Edito" in wb.sheetnames:
        ed = list(wb["Edito"].iter_rows(values_only=True))
        if len(ed) >= 2 and ed[1]:
            # colonnes attendues : Mois | Titre | Texte
            if len(ed[1]) >= 3 and ed[1][2]:
                edito = cell_str(ed[1][2])

    today = date.today()
    n_nouv_actif = n_nouv_expire = n_nouv_sans_date = 0

    items = []
    for row in rows[1:]:
        cuvee = get(row, "Cuvee")
        domaine = get(row, "Domaine")
        prix_str = get(row, "Tarif_HT").replace(",", ".")
        # Une référence est valide si elle a un nom (cuvée OU domaine) et un prix.
        # Beaucoup de vins n'ont pas de cuvée distincte : leur nom = le domaine
        # (ex. "Château Cheval Noir" en Saint-Émilion).
        if (not cuvee and not domaine) or not prix_str:
            continue
        try:
            prix = float(prix_str)
        except ValueError:
            continue
        if prix <= 0:
            continue

        region = get(row, "Region")
        appellation = get(row, "Appellation")
        couleur = deduce_couleur(get(row, "Couleur"), region, cuvee or domaine, appellation)
        fmt, fmt_label = format_from_contenance(get(row, "Contenance_cl"))
        code = get(row, "Code_Vinistoria")
        stock_str = get(row, "Stock")
        try:
            stock = float(stock_str) if stock_str else None
        except ValueError:
            stock = None

        # Si pas de cuvée, on affiche le domaine comme libellé principal
        # et on n'a pas de "domaine" séparé à répéter.
        if cuvee:
            cuvee_aff, domaine_aff = cuvee, domaine
        else:
            cuvee_aff, domaine_aff = domaine, ""

        # Badge "Nouveau" : actif seulement si Statut=Nouveau ET Date_ajout < 60 jours.
        date_ajout = parse_date(get_raw(row, "Date_ajout"))
        est_nouveau = False
        if get(row, "Statut").lower() == "nouveau":
            if date_ajout is None:
                n_nouv_sans_date += 1          # sécurité : pas de date -> pas de badge
            elif (today - date_ajout).days <= NOUVEAU_DUREE_JOURS:
                est_nouveau = True
                n_nouv_actif += 1
            else:
                n_nouv_expire += 1             # > 60 j -> badge retiré automatiquement

        items.append({
            "id": code or f"X{len(items):04d}",
            "cuvee": cuvee_aff,
            "domaine": domaine_aff,
            "appellation": appellation,
            "millesime": get(row, "Millesime"),
            "label_display": get(row, "Label"),
            "label_tags": label_tags(get(row, "Label")),
            "prix": prix,
            "region": region,
            "sous_region": get(row, "Sous_region"),
            "couleur": couleur,
            "format": fmt,
            "format_label": fmt_label,
            "nouveau": est_nouveau,
            "date_ajout": date_ajout.isoformat() if date_ajout else "",
            "pepite": get(row, "Pepite").lower() in ("oui", "x", "true", "1"),
            "exclusivite": get(row, "Exclusivite").lower() in ("oui", "x", "true", "1"),
            "stock": stock,
        })

    log(f"{len(items)} références lues dans la feuille 'Tarif'.")
    log(f"Nouveautés : {n_nouv_actif} affichées (<= {NOUVEAU_DUREE_JOURS} j) | "
        f"{n_nouv_expire} expirées (badge retiré auto) | "
        f"{n_nouv_sans_date} en 'Nouveau' sans Date_ajout (badge masqué).")
    return items, edition_label, edito


# ===================================================================
# Harmonisation (01/12/2026) : sous-régions et millésimes d'un même vin
# ===================================================================
# Les lignes reprises de Vinistoria portent ses libellés de sous-région
# ("Vallée du Rhône Septentrionale"...) ; on les ramène au vocabulaire du
# tarif, sinon un même vin apparaît dans deux rubriques.
SOUS_REGION_ALIAS = {
    "Rhône": {"Vallée du Rhône Septentrionale": "Septentrional", "Vallée du Rhône Méridionale": "Méridional",
              "Vallée du Rhône Régional": "Régionaux", "Vallée du Rhône Régionale": "Régionaux"},
    "Bourgogne": {"Mâconnais": "Maconnais", "Chablisien-Auxerrois": "Chablisien",
                  "Bourgogne-Côteaux Bourguignons": "Régionaux"},
    "Bordeaux": {"Libournais": "Rive Droite", "Médoc": "Rive Gauche", "Graves": "Rive Gauche",
                 "Entre Deux Mers": "Régionaux et Côtes", "Blayais-Bourgeais": "Régionaux et Côtes",
                 "Bordeaux-Bordeaux Supérieur": "Régionaux et Côtes"},
    "Occitanie": {"Sud Ouest": "Sud-Ouest", "Côteaux du Languedoc": "Languedoc Roussillon",
                  "Vin de France": "Languedoc Roussillon"},
    "Provence-Corse": {"Côteaux Varois": "Provence", "Côteaux d'Aix en Provence": "Provence"},
    "Bulles": {"Champagne": "", "Provence": ""},
    "Spiritueux": {"Languedoc Roussillon": ""},
}
# Régions présentées sans sous-rubrique dans le tarif (les sous-régions Vinistoria y sont retirées)
SANS_SOUS_REGION = {"Alsace", "Beaujolais", "Loire", "Jura", "Savoie", "Île-de-France"}


def _cle_vin(it):
    import unicodedata
    def n(s):
        s = unicodedata.normalize("NFD", s or "").encode("ascii", "ignore").decode().lower()
        s = re.sub(r"\b(rouge|blanc|rose|cuvee)\b", " ", s)
        return re.sub(r"[^a-z0-9]+", " ", s).strip()
    return (n(it["domaine"]), n(it["cuvee"]), it["couleur"], it["format"], n(it["appellation"]))


def _annee(m):
    m = str(m or "").strip()
    return int(m[:4]) if re.match(r"^(19|20)\d\d", m) else None


def harmoniser(items):
    """1) sous-régions ramenées au vocabulaire du tarif ;
    2) même vin sur plusieurs millésimes : une ligne « 2023/24 » devient « 2023 » quand le 2024 a sa propre ligne ;
    3) règle d'Alex : l'ancien millésime n'est gardé que s'il reste du stock, sinon seul le suivant apparaît."""
    n_sr = n_mil = 0
    for it in items:
        sr = it["sous_region"]
        if it["region"] in SANS_SOUS_REGION:
            nv = ""
        else:
            nv = SOUS_REGION_ALIAS.get(it["region"], {}).get(sr, sr)
        if nv != sr:
            it["sous_region"] = nv
            n_sr += 1
    # Même vin sur plusieurs lignes (un code Vinistoria par millésime : 6 premiers chiffres communs,
    # ex. 10906424 / 10906425) : une seule ligne affichée, au nom le plus complet, au code du plus ancien
    # millésime qui a encore au moins un carton (6 bt), sinon au plus récent ; millésime « 2024/25 » si deux en ont.
    def pref(it):
        m = re.match(r"^(\d{6})(\d{2}|NM)([A-Z]*)$", str(it["id"]).strip().upper())
        return (m.group(1), m.group(3), it["format"], it["couleur"]) if m else None
    STOP = {"rouge", "blanc", "rose", "cuvee", "domaine", "chateau", "de", "du", "des", "la", "le", "les", "nue", "bio"}
    def mots(it):
        import unicodedata
        s = unicodedata.normalize("NFD", it["cuvee"] or "").encode("ascii", "ignore").decode().lower()
        return {t for t in re.sub(r"[^a-z0-9]+", " ", s).split() if t not in STOP}
    def meme_vin(a, b):
        if a["prix"] and b["prix"] and abs(a["prix"] - b["prix"]) / max(a["prix"], b["prix"]) > 0.05:
            return False
        ya, yb = _annee(a["millesime"]), _annee(b["millesime"])
        if ya and yb and abs(ya - yb) > 1:
            return False
        if re.search(r"\b(19|20)\d\d\b", (a["cuvee"] or "") + " " + (b["cuvee"] or "")):
            return False
        ma, mb = mots(a), mots(b)
        return not ma or not mb or ma <= mb or mb <= ma
    familles = {}
    for it in items:
        k = pref(it)
        if k:
            familles.setdefault(k, []).append(it)
    retirer = set()
    n_fus = 0
    for g in familles.values():
        if len(g) < 2:
            continue
        g = [x for x in g if any(meme_vin(x, y) for y in g if y is not x)]
        if len(g) < 2:
            continue
        def an(x):
            return _annee(x["millesime"]) or 0
        dispo = [x for x in g if (x["stock"] or 0) > 0]
        vivants = sorted([x for x in dispo if (x["stock"] or 0) >= 6] or dispo, key=an)
        montre = vivants[0] if vivants else max(g, key=an)
        nom = max(g, key=lambda x: (not x.get("nouveau"), len(x["cuvee"] or "")))
        ans = sorted({an(x) for x in vivants if an(x)})
        garde = dict(montre)
        garde["cuvee"], garde["domaine"], garde["label_display"], garde["label_tags"] = nom["cuvee"], nom["domaine"] or montre["domaine"], nom["label_display"], nom["label_tags"]
        garde["sous_region"] = nom["sous_region"]
        garde["millesime"] = f"{ans[0]}/{str(ans[-1])[2:]}" if len(ans) > 1 else (str(ans[0]) if ans else montre["millesime"])
        garde["stock"] = sum((x["stock"] or 0) for x in vivants) if vivants else montre["stock"]
        garde["pepite"] = any(x.get("pepite") for x in g)
        montre.clear(); montre.update(garde)
        for x in g:
            if x is not montre:
                retirer.add(id(x))
        n_fus += 1
    gardes = [it for it in items if id(it) not in retirer]
    log(f"Harmonisation : {n_sr} sous-régions corrigées | {n_fus} vins présents sur plusieurs lignes (plusieurs millésimes) "
        f"regroupés en une ligne, {len(retirer)} lignes en double masquées.")
    return gardes


# ===================================================================
# Main
# ===================================================================

def main():
    ap = argparse.ArgumentParser(description="Génère tarif.json depuis TarifVinom_Master.xlsx")
    ap.add_argument("--excel", required=True, help="Fichier maître (.xlsx)")
    ap.add_argument("--output", default="tarif.json", help="Fichier de sortie JSON")
    ap.add_argument("--edition", default="", help="Libellé d'édition (ex. 'Mai 2026')")
    args = ap.parse_args()

    log(f"Lecture de {args.excel}")
    items, edition_from_file, edito = read_master(args.excel)
    items = harmoniser(items)

    if len(items) < MIN_REFERENCES:
        fail(f"seulement {len(items)} références (seuil minimal : {MIN_REFERENCES}). "
             f"Publication annulée pour éviter un catalogue incomplet. "
             f"Vérifiez le fichier (bonne feuille 'Tarif' ? données présentes ?).")

    # Libellé d'édition : argument > feuille Edito > mois courant
    if args.edition:
        edition_label = args.edition
    elif edition_from_file:
        edition_label = edition_from_file
    else:
        mois = ["Janvier", "Février", "Mars", "Avril", "Mai", "Juin", "Juillet",
                "Août", "Septembre", "Octobre", "Novembre", "Décembre"]
        t = date.today()
        edition_label = f"{mois[t.month - 1]} {t.year}"

    # Stats de contrôle (affichées dans les logs du workflow)
    from collections import Counter
    couleurs = Counter(i["couleur"] for i in items)
    log(f"Répartition couleurs : {dict(couleurs)}")
    log(f"Nouveautés : {sum(1 for i in items if i['nouveau'])} | "
        f"Pépites : {sum(1 for i in items if i['pepite'])} | "
        f"Avec stock : {sum(1 for i in items if i['stock'] is not None)}")

    data = {
        "meta": {
            "total": len(items),
            "date_maj": date.today().isoformat(),
            "edition": edition_label,
            "edito": edito,
        },
        "items": items,
    }

    try:
        with open(args.output, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, separators=(",", ":"))
    except Exception as e:
        fail(f"écriture de {args.output} impossible : {e}")

    log(f"OK — {len(items)} références écrites dans {args.output} (édition {edition_label}).")
    sys.exit(0)


if __name__ == "__main__":
    main()
