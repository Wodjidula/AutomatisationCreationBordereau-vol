import tkinter as tk
from tkinter import filedialog, messagebox
import os
from datetime import datetime, timedelta
import shutil
import pandas as pd
import camelot
from docx import Document
import sys
import re

# Impression Windows
try:
    import win32com.client
    PRINT_AVAILABLE = True
except:
    PRINT_AVAILABLE = False

# -------------------------------------------------------
# UTILITAIRE POUR PYINSTALLER
# -------------------------------------------------------
def resource_path(relative_path):
    """Trouve les fichiers même empaquetés dans l’EXE"""
    if os.path.exists(relative_path):
        return relative_path
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_path)
    return relative_path

# -------------------------------------------------------
# SANITIZER POUR LES NOMS DE FICHIERS WINDOWS
# -------------------------------------------------------
def sanitize_filename(name: str) -> str:
    """Supprime les caractères interdits sous Windows."""
    name = str(name)
    name = name.replace("\n", "_").replace("\r", "_")
    name = re.sub(r"[\\/*?:\"<>|]", "_", name)
    name = re.sub(r"\s+", " ", name).strip()
    return name

# -------------------------------------------------------
# CHARGEMENT AIRPORTS
# -------------------------------------------------------
def load_airports():
    return pd.read_csv(resource_path("airports.csv"))

# Variables globales
pdf_path = None
output_dir = None

# -------------------------------------------------------
# SÉLECTION FICHIERS
# -------------------------------------------------------
def choose_pdf():
    global pdf_path
    f = filedialog.askopenfilename(filetypes=[("PDF files", "*.pdf")])
    if f:
        pdf_path = f
        pdf_label.config(text=f"PDF sélectionné : {os.path.basename(f)}")

def choose_output_dir():
    global output_dir
    f = filedialog.askdirectory()
    if f:
        output_dir = f
        output_label.config(text=f"Dossier sélectionné : {f}")

# -------------------------------------------------------
# TRAITEMENT
# -------------------------------------------------------
def iata_to_icao(iata, airports):
    row = airports.loc[airports['iata_code'] == iata, 'icao_code']
    return row.iloc[0] if not row.empty else iata

def fill_template(template_path, output_path, replacements):
    doc = Document(template_path)
    for p in doc.paragraphs:
        for run in p.runs:
            for ph, val in replacements.items():
                if ph in run.text:
                    run.text = run.text.replace(ph, str(val))
    doc.save(output_path)

def process_pdf_and_generate_word(pdf_path, output_dir, date_selected):
    # Lecture du PDF
    tables = camelot.read_pdf(
        pdf_path,
        pages="1",
        flavor="stream",
        row_tol=10,
        column_tol=20,
        strip_text="\n"
    )

    df = tables[0].df

    # Double normalisation pour obtenir les bonnes colonnes
    df.columns = df.iloc[0]
    df = df.drop(0).reset_index(drop=True)
    df.columns = df.iloc[0]
    df = df.drop(0).reset_index(drop=True)

    # Nettoyage colonne N°TYPEIMMAT.
    df['N°TYPEIMMAT_NET'] = df['N°TYPEIMMAT.'].str.replace('-', '', regex=False)

    regex_pattern = r"(\d+)(.+?)([A-Z0-9]{5})$"
    df_extraction = df['N°TYPEIMMAT_NET'].str.extract(regex_pattern)
    df_extraction.columns = ['N°', 'TYPE', 'IMMAT']

    index_start = df.columns.get_loc('N°TYPEIMMAT.') + 1
    df.insert(index_start, 'N°', df_extraction['N°'])
    df.insert(index_start + 1, 'TYPE', df_extraction['TYPE'])
    df.insert(index_start + 2, 'IMMAT', df_extraction['IMMAT'])
    df = df.drop(columns=['N°TYPEIMMAT.', 'N°TYPEIMMAT_NET'])

    # Renommer colonnes
    new_cols = list(df.columns)
    new_cols[3] = 'N° VOL0'
    new_cols[4] = 'HEURE0'
    df.columns = new_cols

    # Conversion IATA → OACI
    df['DESTINATION_IATA'] = df['DESTINATION'].apply(lambda x: str(x).split('/')[0])
    airports = load_airports()
    df['DESTINATION_OACI'] = df['DESTINATION_IATA'].apply(lambda x: iata_to_icao(x, airports))

    template_file = resource_path("modele_bordereau.docx")

    # Génération Word
    for i, (_, row) in enumerate(df.iterrows(), start=1):
        # Sauter les vols annulés
        if row["RMK"] and "CNL" in str(row["RMK"]).upper():
            continue
        if row["N° VOL"] :
            replacements = {
            "<<TYPE>>": row["TYPE"],
            "<<VOL_DEPART>>": row["N° VOL"],
            "<<HEURE>>": row["HEURE"],
            "<<DESTINATION>>": row["DESTINATION_OACI"],
            "<<HEUR>>": date_selected,  # placeholder intact
            }
            num_file = f"{i:02}"
            clean_vol = sanitize_filename(row["N° VOL"])
            filename = sanitize_filename(f"{num_file}_{clean_vol}_{date_selected}.docx")

            output_path = os.path.join(output_dir, filename)
            fill_template(template_file, output_path, replacements)




# -------------------------------------------------------
# LANCEMENT
# -------------------------------------------------------
def generate_bordereaux():
    global pdf_path, output_dir

    if not pdf_path:
        messagebox.showerror("Erreur", "Veuillez sélectionner un fichier PDF.")
        return
    if not output_dir:
        messagebox.showerror("Erreur", "Veuillez choisir un dossier de sortie.")
        return

    # Date
    if date_var.get() == "aujourdhui":
        date_selected = datetime.now().strftime("%d-%m-%Y")
    else:
        date_selected = (datetime.now() + timedelta(days=1)).strftime("%d-%m-%Y")

    # Nettoyage dossier
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
    for f in os.listdir(output_dir):
        p = os.path.join(output_dir, f)
        if os.path.isfile(p):
            os.remove(p)
        else:
            shutil.rmtree(p)

    process_pdf_and_generate_word(pdf_path, output_dir, date_selected)
    messagebox.showinfo("Succès", "Bordereaux générés avec succès !")

# -------------------------------------------------------
# IMPRESSION
# -------------------------------------------------------
def print_bordereaux():
    if not PRINT_AVAILABLE:
        messagebox.showerror("Erreur", "Impression indisponible.")
        return
    if not output_dir or not os.listdir(output_dir):
        messagebox.showerror("Erreur", "Aucun fichier généré.")
        return

    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False

    try:
        for filename in os.listdir(output_dir):
            if filename.endswith(".docx"):
                p = os.path.join(output_dir, filename)
                p = os.path.abspath(p)  # chemin absolu normalisé
                if not os.path.exists(p):
                    continue  # ignorer si le fichier n'existe pas
                try:
                    doc = word.Documents.Open(p)
                    doc.PrintOut()
                    doc.Close(False)
                except Exception as e:
                    print(f"Erreur en ouvrant/imprimant {p} : {e}")
    finally:
        word.Quit()

    messagebox.showinfo("Impression", "Impression terminée !")


# -------------------------------------------------------
# INTERFACE TK
# -------------------------------------------------------
root = tk.Tk()
root.title("Générateur de Bordereaux")
root.geometry("550x480")

title_label = tk.Label(root, text="Générateur automatique de bordereaux",
                       font=("Arial", 16, "bold"))
title_label.pack(pady=10)

tk.Button(root, text="Choisir le PDF", command=choose_pdf,
          font=("Arial", 12), bg="#f0a500", fg="black").pack(pady=5)
pdf_label = tk.Label(root, text="Aucun PDF sélectionné", font=("Arial", 10))
pdf_label.pack()

tk.Button(root, text="Choisir dossier de sortie", command=choose_output_dir,
          font=("Arial", 12), bg="#4caf50", fg="white").pack(pady=5)
output_label = tk.Label(root, text="Aucun dossier sélectionné", font=("Arial", 10))
output_label.pack()

date_var = tk.StringVar(value="aujourdhui")
tk.Radiobutton(root, text="Date du jour", variable=date_var, value="aujourdhui",
               font=("Arial", 12)).pack()
tk.Radiobutton(root, text="Date de demain", variable=date_var, value="demain",
               font=("Arial", 12)).pack()

tk.Button(root, text="Générer bordereaux", command=generate_bordereaux,
          font=("Arial", 12), bg="#2196f3", fg="white").pack(pady=10)
tk.Button(root, text="Imprimer", command=print_bordereaux,
          font=("Arial", 12), bg="#ff5722", fg="white").pack(pady=5)

# ----- CRÉDIT EN BAS -----
credit_label = tk.Label(root, text="Créé par Komlanvi AFIDEGNON, Ing METEO",
                        font=("Arial", 10, "italic"), fg="gray")
credit_label.pack(side="bottom", pady=5)


root.mainloop()
