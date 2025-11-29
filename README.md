✈️ Générateur automatique de Bordereaux de Vol

![Mon image](assets/images/imageDuGenerateur.png)


Application Tkinter pour générer automatiquement des bordereaux à partir d'un PDF de planning de vols.
![Mon image](assets/images/programmeDesVols.png)

Ce projet transforme un fichier PDF contenant les vols du jour en plusieurs fichiers Word .docx remplis automatiquement à partir d’un modèle.

le Bordereau contient les informations du vol et un recap des elements meteo fournis dans la documentation de vol.

L’application est pensée pour être simple, rapide, et adaptée à l’usage opérationnel des météorologues et agents d’exploitation.

🚀 Fonctionnalités principales

📄 Extraction automatique des vols depuis un PDF (Camelot)

📝 Génération automatique des bordereaux Word (.docx)

🛫 Conversion IATA → ICAO via un fichier airports.csv

🔄 Nettoyage automatique des fichiers dans le dossier de sortie

🖨️ Impression directe (si Word + imprimante installés)

🎨 Interface graphique simple via Tkinter

👤 Crédit intégré : “Créé par Komlanvi AFIDEGNON, Ing METEO”

🧰 Technologies utilisées
| Outil / Lib      | Rôle                              |
| ---------------- | --------------------------------- |
| **Python 3.10+** | Langage principal                 |
| **Tkinter**      | Interface graphique               |
| **Camelot**      | Extraction de tableaux depuis PDF |
| **Pandas**       | Manipulation des données des vols |
| **python-docx**  | Génération des fichiers Word      |
| **pywin32**      | Impression via Microsoft Word     |
| **PyInstaller**  | Création de l'exécutable portable |



## 📁 Structure du projet


📦 bordereau-vol-generator
├── app.py # Code principal de l'application
├── airports.csv # Base de données IATA → OACI
├── modele_bordereau.docx # Modèle Word utilisé pour générer les bordereaux
├── README.md # Documentation du projet
├── requirements.txt # Dépendances Python
└── assets/
└── images/
└── screenshot_app.png # Capture d’écran de l’interface (optionnel)


## ▶️ Lancer l'application

Installer les dépendances :

pip install pandas camelot-py python-docx pywin32


Camelot nécessite Ghostscript.
Télécharger ici : https://ghostscript.com/releases/

Exécuter l’application :

python app.py

🏗️ Générer l’exécutable (.exe)

Installer PyInstaller :

pip install pyinstaller


Générer un exécutable portable :

pyinstaller --onefile --windowed --add-data "modele_bordereau.docx;." --add-data "airports.csv;." app.py

 py -m PyInstaller --onefile --windowed --add-data "modele_bordereau.docx;." --add-data "airports.csv;." app.py


Le fichier final se trouve dans :

dist/app.exe

📜 Licence

Projet libre d'utilisation pour les besoins opérationnels.

👤 Auteur

Komlanvi AFIDEGNON
Ingénieur Météorologue 🇹🇬
Créateur de l'application