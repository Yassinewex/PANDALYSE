====================================================================
PANDALYSE - GUIDE DE DEPLOIEMENT ET D'EXECUTION
====================================================================

1. DESCRIPTION DU PROJET
Pandalyse est une application web intelligente d'analyse de donnees en
langage naturel (francais, arabe, darija et anglais) basee sur Python,
pandas, NumPy, matplotlib, Plotly et Streamlit. Elle permet de charger
des fichiers (CSV, Excel, TXT/TSV, PDF), d'obtenir des statistiques,
un diagnostic qualite, des graphiques et du code Python controle, puis
d'exporter les resultats (PDF, Excel, CSV, script .py).

2. CONTENU DU DEPOT GITHUB
- pandalyse_project/ : code source (pandalyse_agent.py), configuration
  (.streamlit/config.toml), dependances (requirements.txt), jeu de
  donnees exemple (sample_datasets/Dataset_ozone.pdf) et sorties
  (outputs/).
- Pandalyse rapport 5.pdf : rapport complet du projet.
- Pandalyse_presentation.pptx : support de presentation.
- readme.txt : ce guide de deploiement.

3. PREREQUIS
- Python 3.x installe sur la machine.
- Connexion internet (pour installer les bibliotheques via pip).

4. INSTALLATION ET DEPLOIEMENT LOCAL
1) Ouvrir un terminal dans le dossier du projet :
   cd pandalyse_project

2) Installer les dependances :
   pip install -r requirements.txt

3) Lancer l'application Streamlit :
   streamlit run pandalyse_agent.py

4) Ouvrir l'interface dans le navigateur a l'adresse :
   http://localhost:8501

5. TEST AUTOMATIQUE INTEGRE
Pour verifier le bon fonctionnement de l'application en ligne de commande :
python pandalyse_agent.py --test

6. AUTEURS
- Hibat-Allah El Kadi (SM10030/18)
- Yassir Lougaghi (SM10008/24)
- Mohamed Yassin El Ouchki (SM10061/23)
Annee scolaire : 2026/2027
