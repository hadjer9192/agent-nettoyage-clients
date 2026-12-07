@echo off
cd /d "%~dp0"
echo Installation des paquets (la premiere fois seulement, connexion Internet requise)...
python -m pip install -q -r requirements.txt
echo Lancement de l agent : il s ouvre dans votre navigateur.
python -m streamlit run app_nettoyage.py
pause
