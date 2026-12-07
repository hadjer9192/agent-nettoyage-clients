"""Agent de nettoyage de données clients : version locale, sans IA.

Lancer :  python -m streamlit run app_nettoyage.py
"""
from pathlib import Path

import pandas as pd
import streamlit as st

from moteur_nettoyage import (ACTIONS, TYPES, a_corriger, assistant, colonne_cle, diagnostiquer, espaces,
                              lire_fichier, nettoyer, plan_par_defaut, vers_csv, vers_excel)

DOSSIER = Path(__file__).parent
EXEMPLE = DOSSIER / "exemple_clients.xlsx"
ORANGE = "background-color:#F6E2D2;color:#8A3D14"
VERT = "background-color:#E3EBDA"
APERCU = 200  # lignes affichées dans les tableaux

st.set_page_config(page_title="Agent de nettoyage clients", layout="wide")
st.markdown("""<style>
div[data-testid="stMetric"]{background:#FCF9F1;border:1px solid #D6CDB4;border-radius:14px;padding:10px 14px}
div[data-testid="stMetricValue"]{color:#123D2B}
.petit{color:#4A5A50;font-size:0.9rem}
</style>""", unsafe_allow_html=True)

ss = st.session_state
for cle, val in {"df": None, "nom": "", "propre": None, "modifs": None, "bilan": None, "messages": [], "fichier_id": None}.items():
    ss.setdefault(cle, val)


# ---------- fonctions d'état ----------
def charger(df, nom):
    plan = plan_par_defaut(df)
    ss.df, ss.nom, ss.propre, ss.modifs, ss.bilan = df, nom, None, None, None
    for i, c in enumerate(df.columns):
        ss[f"type_{i}"] = plan[c]["type"]
        ss[f"actif_{i}"] = True
    ss.opt_doublons, ss.opt_cle, ss.opt_vides = True, colonne_cle(plan), True
    d = diagnostiquer(df, plan)
    fin = f", et {d['formats_date']} formats de date différents" if d["formats_date"] > 1 else ""
    ss.messages = [("assistant",
                    f"J'ai lu « {nom} » : {d['lignes']} lignes et {d['colonnes']} colonnes.\n\n"
                    f"Premier constat : {d['doublons']} doublons probables, {d['mal_ecrites']} cellules mal écrites, "
                    f"{d['vides']} cellules vides{fin}.\n\n"
                    "J'ai préparé un plan à gauche. Dites-moi ce qu'il faut changer, ou écrivez « aide ».")]


def charger_exemple():
    charger(lire_fichier(EXEMPLE), "exemple_clients.xlsx (données fictives)")
    ss.fichier_id = None


def plan_actuel():
    return {c: {"type": ss[f"type_{i}"], "actif": ss[f"actif_{i}"]} for i, c in enumerate(ss.df.columns)}


def appliquer(plan, options):
    for i, c in enumerate(ss.df.columns):
        ss[f"type_{i}"], ss[f"actif_{i}"] = plan[c]["type"], plan[c]["actif"]
    ss.opt_doublons, ss.opt_vides = options["doublons"], options["vides"]
    if options.get("cle") in ss.df.columns:
        ss.opt_cle = options["cle"]


def envoyer(texte=None):
    texte = (texte or ss.get("question", "")).strip()
    if not texte or ss.df is None:
        return
    ss.messages.append(("user", texte))
    options = {"doublons": ss.opt_doublons, "cle": ss.opt_cle, "vides": ss.opt_vides}
    reponse, plan, options = assistant(texte, ss.df, plan_actuel(), options, ss.propre)
    appliquer(plan, options)
    ss.messages.append(("assistant", reponse))


def lancer_nettoyage():
    ss.propre, ss.modifs, ss.bilan = nettoyer(ss.df, plan_actuel(), ss.opt_doublons, ss.opt_cle, ss.opt_vides)
    b = ss.bilan
    ss.messages.append(("assistant",
                        f"C'est fait : {b['lignes_avant']} lignes au départ, {b['lignes_apres']} à l'arrivée. "
                        f"{b['doublons_supprimes']} doublons supprimés, {b['cellules_corrigees']} cellules corrigées, "
                        f"{b['vides_remplies']} cellules vides remplies.\n\nVérifiez quelques lignes dans l'onglet « Après » "
                        "avant d'utiliser le fichier."))


# ---------- en-tête et chargement ----------
st.title("Agent de nettoyage de données clients")
st.markdown('<p class="petit">100 % local et sans IA : vos données ne quittent pas votre ordinateur.</p>',
            unsafe_allow_html=True)

gauche, droite = st.columns([3, 2], gap="large")

with gauche:
    with st.container(border=True):
        fichier = st.file_uploader("Déposez votre fichier clients (Excel ou CSV)", type=["xlsx", "xls", "csv", "txt"])
        if fichier is not None and ss.fichier_id != (fichier.name, fichier.size):
            try:
                charger(lire_fichier(fichier, fichier.name), fichier.name)
                ss.fichier_id = (fichier.name, fichier.size)
            except Exception as e:  # fichier illisible
                st.error(f"Impossible de lire ce fichier : {e}")
        st.button("Essayer avec l'exemple", on_click=charger_exemple, disabled=not EXEMPLE.exists())
        if ss.df is not None:
            st.caption(f"{ss.nom} · {len(ss.df)} lignes, {len(ss.df.columns)} colonnes")

df = ss.df
if df is None:
    with droite:
        with st.chat_message("assistant"):
            st.markdown("Bonjour ! Déposez votre fichier clients, ou essayez avec l'exemple. Je repère les doublons, "
                        "les formats incohérents et les cellules vides, puis je vous propose un plan de nettoyage.")
    st.stop()

# ---------- diagnostic ----------
with gauche:
    plan = plan_actuel()
    d = diagnostiquer(df, plan, ss.opt_cle)
    st.subheader("Diagnostic")
    m = st.columns(3)
    m[0].metric("Lignes", d["lignes"])
    m[1].metric("Doublons probables", d["doublons"])
    m[2].metric("Cellules mal écrites", d["mal_ecrites"])
    m = st.columns(3)
    m[0].metric("Formats de date", d["formats_date"])
    m[1].metric("Formats de téléphone", d["formats_tel"])
    m[2].metric("Cellules vides", d["vides"])

    # ---------- plan ----------
    st.subheader("Plan de nettoyage")
    for i, c in enumerate(df.columns):
        c1, c2, c3 = st.columns([0.5, 3, 2], vertical_alignment="center")
        c1.checkbox(f"Nettoyer {c}", key=f"actif_{i}", label_visibility="collapsed")
        action = ACTIONS[ss[f"type_{i}"]] if ss[f"actif_{i}"] else "Colonne laissée telle quelle"
        c2.markdown(f"**{c}**  \n<span class='petit'>{action}</span>", unsafe_allow_html=True)
        c3.selectbox(f"Type de {c}", options=list(TYPES), format_func=TYPES.get, key=f"type_{i}",
                     label_visibility="collapsed")
    o1, o2 = st.columns([2, 2], vertical_alignment="center")
    o1.checkbox("Supprimer les doublons, avec la colonne :", key="opt_doublons")
    o2.selectbox("Colonne des doublons", options=list(df.columns), key="opt_cle", label_visibility="collapsed")
    st.checkbox("Remplacer les cellules vides par « Non renseigné »", key="opt_vides")
    st.button("Nettoyer le fichier", type="primary", on_click=lancer_nettoyage)

    # ---------- avant / après ----------
    st.subheader("Avant / Après")
    if ss.bilan:
        b = ss.bilan
        r = st.columns(3)
        r[0].metric("Lignes", f"{b['lignes_avant']} → {b['lignes_apres']}")
        r[1].metric("Doublons supprimés", b["doublons_supprimes"])
        r[2].metric("Cellules corrigées", b["cellules_corrigees"])

    avant, apres = st.tabs(["Avant", "Après"])
    with avant:
        vue = df.head(APERCU)
        masque = a_corriger(vue, plan)
        css = pd.DataFrame("", index=vue.index, columns=vue.columns).mask(masque, ORANGE)
        if ss.opt_doublons:
            cles = df[ss.opt_cle].map(espaces).str.lower()
            doublon = (cles.duplicated() & (cles != "")).head(APERCU)
            css.loc[doublon] = css.loc[doublon] + ";text-decoration:line-through;opacity:0.6"
        st.dataframe(vue.style.apply(lambda _: css, axis=None), hide_index=True)
        st.caption(f"En orange : à corriger · barré : doublon · {min(APERCU, len(df))} premières lignes sur {len(df)}.")
    with apres:
        if ss.propre is None:
            st.info("Cliquez sur « Nettoyer le fichier » pour voir le résultat.")
        else:
            vue = ss.propre.head(APERCU)
            css = pd.DataFrame("", index=vue.index, columns=vue.columns).mask(ss.modifs.head(APERCU), VERT)
            st.dataframe(vue.style.apply(lambda _: css, axis=None), hide_index=True)
            st.caption(f"En vert : cellules corrigées · {min(APERCU, len(ss.propre))} premières lignes sur {len(ss.propre)}.")
            nom = Path(ss.nom.split(" (")[0]).stem + "_propre"
            t1, t2 = st.columns(2)
            t1.download_button("Télécharger en Excel", vers_excel(ss.propre), file_name=f"{nom}.xlsx", type="primary",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            t2.download_button("Télécharger en CSV", vers_csv(ss.propre), file_name=f"{nom}.csv", mime="text/csv")

# ---------- assistant ----------
with droite:
    st.subheader("Assistant")
    st.caption("Sans IA : il comprend des phrases simples. Écrivez « aide » pour la liste.")
    with st.container(height=480):
        for role, texte in ss.messages:
            with st.chat_message(role):
                st.markdown(texte.replace("\n", "  \n"))
    s1, s2, s3 = st.columns(3)
    s1.button("Diagnostic", on_click=envoyer, args=("diagnostic",))
    s2.button("Garder les doublons", on_click=envoyer, args=("garde les doublons",))
    s3.button("Aide", on_click=envoyer, args=("aide",))
    with st.form("chat", clear_on_submit=True):
        st.text_input("Votre message", key="question", label_visibility="collapsed",
                      placeholder="ex. « ne touche pas à Ville » ou « qui habite à Lyon ? »")
        st.form_submit_button("Envoyer", type="primary", on_click=envoyer)
