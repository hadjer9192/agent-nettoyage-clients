#!/bin/bash
cd "$(dirname "$0")"
echo "Installation des paquets (la première fois seulement, connexion Internet requise)..."
python3 -m pip install -q -r requirements.txt
echo "Lancement de l'agent : il s'ouvre dans votre navigateur."
python3 -m streamlit run app_nettoyage.py
