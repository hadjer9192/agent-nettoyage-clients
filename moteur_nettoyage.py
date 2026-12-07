"""Moteur de nettoyage de données clients (sans IA, 100 % local).

Utilisé par app_nettoyage.py, mais utilisable seul :
    from moteur_nettoyage import *
    df = lire_fichier("clients.xlsx")
    plan = plan_par_defaut(df)
    propre, modifs, bilan = nettoyer(df, plan)
"""
import re
import unicodedata

import pandas as pd

TYPES = {
    "nom": "Nom / prénom",
    "ville": "Ville",
    "email": "Email",
    "telephone": "Téléphone (FR)",
    "date": "Date",
    "texte": "Texte",
    "ignorer": "Ne pas toucher",
}
ACTIONS = {
    "nom": "Espaces en trop + Majuscule Initiale",
    "ville": "Espaces en trop + Majuscule Initiale",
    "email": "Espaces en trop + minuscules",
    "telephone": "Format 06 12 34 56 78",
    "date": "Format JJ/MM/AAAA",
    "texte": "Espaces en trop",
    "ignorer": "Aucune modification",
}


# ---------- règles de nettoyage, valeur par valeur ----------
def espaces(v):
    return re.sub(r"\s+", " ", str(v)).strip()


def majuscules(v):
    s = espaces(v).lower()
    return re.sub(r"(^|[\s\-'’])(\w)", lambda m: m.group(1) + m.group(2).upper(), s)


def telephone(v):
    d = re.sub(r"\D", "", str(v))
    if not d:
        return ""
    if d.startswith("0033"):
        d = d[2:]
    if len(d) == 11 and d.startswith("33"):
        d = "0" + d[2:]
    if len(d) == 9:
        d = "0" + d
    if len(d) != 10:
        return espaces(v)  # numéro étranger ou incomplet : on ne l'invente pas
    return " ".join(d[i:i + 2] for i in range(0, 10, 2))


def date(v):
    s = espaces(v)
    if not s:
        return ""
    m = re.match(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", s)  # 2024-03-15 (ou 2024-03-15 00:00:00)
    if m:
        a, mo, j = m.groups()
    else:
        m = re.match(r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2}|\d{4})$", s)  # 15/03/2024, 15.03.24
        if not m:
            return s
        j, mo, a = m.groups()
        if len(a) == 2:
            a = "20" + a
    j, mo = int(j), int(mo)
    if not (1 <= mo <= 12 and 1 <= j <= 31):
        return s  # date douteuse : laissée telle quelle
    return f"{j:02d}/{mo:02d}/{a}"


REGLES = {
    "nom": majuscules,
    "ville": majuscules,
    "email": lambda v: espaces(v).lower(),
    "telephone": telephone,
    "date": date,
    "texte": espaces,
    "ignorer": lambda v: v,
}


# ---------- lecture et plan ----------
def lire_fichier(fichier, nom=None):
    """Lit un Excel ou un CSV (chemin ou fichier envoyé) ; tout est lu comme du texte."""
    nom = (nom or getattr(fichier, "name", str(fichier))).lower()
    if nom.endswith((".csv", ".txt")):
        df = pd.read_csv(fichier, dtype=str, sep=None, engine="python", encoding="utf-8-sig")
    else:
        df = pd.read_excel(fichier, dtype=str)
    df = df.fillna("")
    df.columns = [espaces(c) or f"Colonne {i + 1}" for i, c in enumerate(df.columns)]
    return df.loc[~(df == "").all(axis=1)].reset_index(drop=True)


def sans_accents(s):
    return "".join(c for c in unicodedata.normalize("NFD", str(s).lower()) if unicodedata.category(c) != "Mn")


def deviner_type(nom_colonne, valeurs):
    n = sans_accents(nom_colonne)
    if "mail" in n:
        return "email"
    if re.search(r"tel|phone|portable|mobile", n):
        return "telephone"
    if re.search(r"date|inscri|naiss|creation", n):
        return "date"
    if re.search(r"ville|city|commune", n):
        return "ville"
    if re.search(r"nom|name", n):
        return "nom"
    ech = [v for v in valeurs if v][:30]
    if ech and all("@" in v for v in ech):
        return "email"
    return "texte"


def plan_par_defaut(df):
    return {c: {"type": deviner_type(c, df[c].tolist()), "actif": True} for c in df.columns}


def colonne_cle(plan):
    return next((c for c, p in plan.items() if p["type"] == "email"), next(iter(plan)))


# ---------- diagnostic ----------
def diagnostiquer(df, plan, cle=None):
    cle = cle or colonne_cle(plan)
    d = {"lignes": len(df), "colonnes": len(df.columns), "vides": 0, "mal_ecrites": 0,
         "doublons": 0, "formats_date": 0, "formats_tel": 0, "par_colonne": {}}
    for c in df.columns:
        t = plan[c]["type"]
        vals = df[c]
        vides = int((vals.str.strip() == "").sum())
        a_corriger = int(sum(1 for v in vals if v.strip() and REGLES[t](v) != v))
        info = {"type": t, "vides": vides, "a_corriger": a_corriger}
        if t in ("date", "telephone"):
            formes = {re.sub(r"\d", "9", v.strip()) for v in vals if v.strip()}
            info["formats"] = len(formes)
            d["formats_date" if t == "date" else "formats_tel"] = max(d["formats_date" if t == "date" else "formats_tel"], len(formes))
        d["vides"] += vides
        d["mal_ecrites"] += a_corriger
        d["par_colonne"][c] = info
    if cle in df.columns:
        k = df[cle].map(espaces).str.lower()
        k = k[k != ""]
        d["doublons"] = int(len(k) - k.nunique())
    return d


def a_corriger(df, plan):
    """Tableau vrai/faux : cellules qui vont changer (ou vides)."""
    return pd.DataFrame({c: [plan[c]["actif"] and (REGLES[plan[c]["type"]](v) != v or not v.strip()) for v in df[c]]
                         for c in df.columns}, index=df.index)


# ---------- nettoyage ----------
def nettoyer(df, plan, supprimer_doublons=True, cle=None, remplir_vides=True, texte_vide="Non renseigné"):
    cle = cle or colonne_cle(plan)
    propre = df.copy()
    for c in df.columns:
        if plan[c]["actif"] and plan[c]["type"] != "ignorer":
            propre[c] = df[c].map(REGLES[plan[c]["type"]])
    modifs = propre.ne(df)
    corrigees = int(modifs.values.sum())
    doublons = 0
    if supprimer_doublons and cle in propre.columns:
        k = propre[cle].map(espaces).str.lower()
        garder = ~(k.duplicated() & (k != ""))
        doublons = int((~garder).sum())
        propre, modifs, df_ref = propre[garder], modifs[garder], df[garder]
        corrigees = int(modifs.values.sum())
    vides = 0
    if remplir_vides:
        masque = propre.apply(lambda s: s.str.strip() == "")
        vides = int(masque.values.sum())
        propre = propre.mask(masque, texte_vide)
        modifs = modifs | masque
    bilan = {"lignes_avant": len(df), "lignes_apres": len(propre), "doublons_supprimes": doublons,
             "cellules_corrigees": corrigees, "vides_remplies": vides}
    return propre.reset_index(drop=True), modifs.reset_index(drop=True), bilan


def vers_excel(df):
    import io
    buf = io.BytesIO()
    df.to_excel(buf, index=False, sheet_name="Clients")
    return buf.getvalue()


def vers_csv(df):
    return df.to_csv(index=False, sep=";").encode("utf-8-sig")


# ---------- assistant à règles (sans IA) ----------
AIDE = """Voici ce que je comprends :
• « ne touche pas à Ville » ou « ignore Ville »
• « nettoie Ville »
• « Date d'inscription est une date » (types : nom, ville, email, téléphone, date, texte)
• « garde les doublons » / « supprime les doublons »
• « doublons sur Téléphone »
• « laisse les vides » / « remplis les vides »
• « qui habite à Lyon ? » ou « cherche Martin »
• « diagnostic »"""

MOTS_TYPES = {"date": "date", "email": "email", "mail": "email", "telephone": "telephone", "tel": "telephone",
              "ville": "ville", "nom": "nom", "prenom": "nom", "texte": "texte"}


def _trouver_colonne(texte, colonnes):
    t = sans_accents(texte)
    trouvees = sorted((c for c in colonnes if sans_accents(c) in t), key=len, reverse=True)
    return trouvees[0] if trouvees else None


def assistant(texte, df, plan, options, propre=None):
    """Comprend une phrase simple. Renvoie (réponse, plan, options) ; plan et options sont modifiés sur place."""
    t = sans_accents(texte).strip()
    col = _trouver_colonne(texte, list(df.columns))

    if not t or re.search(r"\baide\b|que sais-tu|quoi faire|commandes", t):
        return AIDE, plan, options
    if re.match(r"(bonjour|salut|hello|coucou|merci)", t):
        return "Bonjour ! Je suis l'assistant de nettoyage (sans IA, tout reste sur votre ordinateur).\n\n" + AIDE, plan, options

    if re.search(r"diagnostic|probleme|erreur|bilan", t):
        d = diagnostiquer(df, plan, options.get("cle"))
        pire = max(d["par_colonne"].items(), key=lambda kv: kv[1]["a_corriger"])
        return (f"{d['lignes']} lignes : {d['doublons']} doublons probables, {d['mal_ecrites']} cellules mal écrites, "
                f"{d['vides']} cellules vides. La colonne la plus abîmée est « {pire[0]} » "
                f"({pire[1]['a_corriger']} cellules à corriger)."), plan, options

    if "doublon" in t:
        if re.search(r"gard|conserv|laiss|ne supprime pas|pas supprim", t):
            options["doublons"] = False
            return "D'accord, je garde les doublons.", plan, options
        if col and re.search(r"\bsur\b|avec|par|colonne", t):
            options["doublons"], options["cle"] = True, col
            return f"Les doublons seront détectés avec la colonne « {col} ».", plan, options
        options["doublons"] = True
        return f"Je supprimerai les doublons (colonne « {options.get('cle') or colonne_cle(plan)} »).", plan, options

    if "vide" in t:
        if re.search(r"laiss|ne rempli|pas rempli|garde", t):
            options["vides"] = False
            return "D'accord, je laisse les cellules vides telles quelles.", plan, options
        options["vides"] = True
        return "Les cellules vides seront remplacées par « Non renseigné ».", plan, options

    m = re.search(r"(?:qui habite|habitent|habite) (?:a|au|en) (.+?)\s*\??$", t) or re.search(r"(?:cherche|trouve|recherche|montre)\s+(.+?)\s*\??$", t)
    if m:
        mot = m.group(1).strip(" ?!.«»\"'")
        src = propre if propre is not None else df
        masque = src.apply(lambda s: s.map(sans_accents).str.contains(re.escape(mot), regex=True)).any(axis=1)
        res = src[masque]
        if res.empty:
            return f"Je ne trouve aucune ligne contenant « {mot} ».", plan, options
        cols = list(src.columns)[:3]
        lignes = "\n".join("• " + " · ".join(str(r[c]) for c in cols) for _, r in res.head(8).iterrows())
        plus = f"\n… et {len(res) - 8} autres." if len(res) > 8 else ""
        return f"{len(res)} ligne(s) trouvée(s) :\n{lignes}{plus}", plan, options

    if col:
        if re.search(r"ne touche|touche pas|ignore|laisse|ne nettoie pas|pas toucher", t):
            plan[col]["actif"] = False
            return f"OK, je ne touche pas à la colonne « {col} ».", plan, options
        nouveau = next((MOTS_TYPES[w] for w in re.findall(r"\w+", t.replace(sans_accents(col), " ", 1)) if w in MOTS_TYPES), None)
        if nouveau and re.search(r"\best\b|type|c'est|comme", t):
            plan[col] = {"type": nouveau, "actif": True}
            return f"« {col} » est maintenant traitée comme : {TYPES[nouveau]} ({ACTIONS[nouveau]}).", plan, options
        if re.search(r"nettoie|active|corrige|reprends", t):
            plan[col]["actif"] = True
            return f"La colonne « {col} » sera nettoyée ({ACTIONS[plan[col]['type']]}).", plan, options

    return "Je n'ai pas compris. Écrivez « aide » pour voir les phrases que je comprends.", plan, options
