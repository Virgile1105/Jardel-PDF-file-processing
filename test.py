# Installation des bibliothèques (à exécuter une seule fois dans Colab)

import re
import pandas as pd
import io
import os
import glob
import pdfplumber

# 📁 Définir le dossier contenant les PDF
folder_path = r"C:\Users\virgi\OneDrive - INAPA IPG\Documents\pdf_a_traiter"

pdf_files = glob.glob(os.path.join(folder_path, '*.pdf'))
if not pdf_files:
    print("Aucun fichier PDF trouvé dans le dossier.")
    exit()
def extract_blocs(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[0]
        height = page.height
        marge = 2.0

        # Fonction utilitaire bbox
        def bbox(x0, y0, x1, y1):
            return [x0, height - y1 - marge, x1, height - y0 + marge]

        def read_zone(bbox_coords):
            text = page.within_bbox(bbox_coords).extract_text()
            return text.strip() if text else ""

        # Champs fixes
        result = {
            "date_pickup": read_zone(bbox(31.23, 545.626, 91.66199999999999, 557.626)),
            "date_livraison": read_zone(bbox(307.71, 545.626, 368.14, 557.626)),

            "charg_raison_sociale": read_zone(bbox(31.23, 507.226, 307.0, 519.226)),
            "charg_adresse_1": read_zone(bbox(31.23, 493.786, 307.0, 505.786)),
            "charg_adresse_2": read_zone(bbox(31.23, 480.346, 307.0, 492.346)),
            "charg_pays": read_zone(bbox(31.23, 466.906, 38.562, 478.906)),
            "charg_code_postal": read_zone(bbox(41.79, 466.906, 75.342, 478.906)),
            "charg_ville": read_zone(bbox(78.75, 466.906, 307.0, 478.906)),

            "livr_raison_sociale": read_zone(bbox(307.71, 507.226, 530.0, 519.226)),
            "livr_adresse_1": read_zone(bbox(307.71, 493.786, 530.0, 505.786)),
            "livr_adresse_2": read_zone(bbox(307.71, 480.346, 530.0, 492.346)),
            "livr_pays": read_zone(bbox(307.71, 466.906, 315.042, 478.906)),
            "livr_code_postal": read_zone(bbox(318.27, 466.906, 351.823, 478.906)),
            "livr_ville": read_zone(bbox(353.31, 466.906, 530.0, 478.906)),

            "poids": read_zone(bbox(256.82, 390.106, 310.00, 402.106)),
            "nb_palette": read_zone(bbox(469.47, 390.106, 502.39, 402.106)),

            "reference": read_zone(bbox(347.54, 584.026, 530.00, 596.026)),
            "ref_commande_client": read_zone(bbox(31.23, 428.506, 307.00, 440.506)),
        }


    # 🔍 Texte brut de la page pour les commentaires
    full_text = page.extract_text()

    # 📌 Commentaire chargement : entre "Chargement:" et "Livraison:"
    match_comment_enlev = re.search(r'Chargement:\n(.*?)\nLivraison:', full_text, re.DOTALL)
    comment_enlev = match_comment_enlev.group(1).strip() if match_comment_enlev else "Non trouvé"

    # 📌 Commentaire livraison : entre "Livraison:" et "Prix de transport"
    match_comment_livr = re.search(r'Livraison:\n(.*?)(?:Prix de transport)', full_text, re.DOTALL)
    comment_livr = match_comment_livr.group(1).strip() if match_comment_livr else "Non trouvé"

    result["commentaire_enlevement"] = comment_enlev
    result["commentaire_livraison"] = comment_livr

    return result


# 📤 Traiter tous les fichiers PDF et stocker les résultats
all_data = []
error_log = []
for pdf_path in pdf_files:
    try:
        donnees = extract_blocs(pdf_path)
        donnees['nom_fichier'] = os.path.basename(pdf_path)
        all_data.append(donnees)
    except Exception as e:
        error_log.append(f"{pdf_path}: {str(e)}")

# Enregistrer les erreurs dans erreur.txt s'il y en a
if error_log:
    result_dir = r"C:\Users\virgi\OneDrive - INAPA IPG\Documents\pdf_a_traiter\result"
    os.makedirs(result_dir, exist_ok=True)
    with open(os.path.join(result_dir, "erreur.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(error_log))

# Colonnes du template final
template_columns = [
    "Compte", "client", "Date Pickup", "Référence pickup", "Société", "Adresse", "Adresse (ligne 2)", "Code postal Pickup", "Ville", "Pays", "Prénom contact", "Nom Contact", "Téléphone", "Email contact", "Commentaires enlèvement", "Date de livraison", "Référence livraison", "Société livraison", "Adresse livraison", "Adresse (ligne 2) livraison", "Code postal livraison", "Ville livraison", "Pays", "Prénom contact", "Nom Contact", "Téléphone", "Email contact", "Commentaires livraison", "Nombre de palette", "Poids", "Référence", "Manutention Simple", "Manutention Avec Dépotage", "Livraison à l étage ou dans un local", "Livraison avec dispatch", "Pal. Non Std.", "Liv. avec VL", "Hayon", "Liv. avec RDV", "Message"
]

# Correspondance des champs extraits vers le template
def map_to_template(donnees):
    def code_pays(val):
        code = str(val).strip().upper()
        match code:
            case 'F':
                return 'FR'
            # Ajoute ici d'autres cas selon tes besoins
            case _:
                return '??'
    def clean_comment(val):
        import re
        if not val or val == "Non trouvé":
            return ""
        txt = str(val).strip()
        txt = re.sub(r'[\r\n]+', ' - ', txt)
        txt = re.sub(r'\s+', ' ', txt)
        txt = re.sub(r'(-\s*){2,}', ' - ', txt)
        result = txt.strip(' -').strip()
        return result

    def extract_phone(val):
        import re
        if not val or val == "Non trouvé":
            return ""
        # Recherche tous les numéros de téléphone français
        phones = re.findall(r'(0[67]\d{8}|0\d([ .-]?\d{2}){4,5})', str(val))
        # Priorité aux numéros commençant par 06 ou 07
        for phone in phones:
            if phone[0].startswith(('06', '07')):
                return phone[0]
        # Sinon, prendre le premier numéro trouvé
        return phones[0][0] if phones else ""
    return {
        "Compte": "3000069272",
        "client": "JARDEL AGENCE LISSES",
        "Date Pickup": donnees.get("date_pickup", ""),
        "Référence pickup": donnees.get("reference", ""),
        "Société": donnees.get("charg_raison_sociale", ""),
        "Adresse": donnees.get("charg_adresse_1", ""),
        "Adresse (ligne 2)": donnees.get("charg_adresse_2", ""),
        "Code postal Pickup": donnees.get("charg_code_postal", ""),
        "Ville": donnees.get("charg_ville", ""),
        "Pays": code_pays(donnees.get("charg_pays", "")),
        "Prénom contact": "",
        "Nom Contact": "",
        "Téléphone": extract_phone(donnees.get("commentaire_enlevement", "")),
        "Email contact": "",
        "Commentaires enlèvement": clean_comment(donnees.get("commentaire_enlevement", "")),
        "Date de livraison": donnees.get("date_livraison", ""),
        "Référence livraison": donnees.get("ref_commande_client", ""),
        "Société livraison": donnees.get("livr_raison_sociale", ""),
        "Adresse livraison": donnees.get("livr_adresse_1", ""),
        "Adresse (ligne 2) livraison": donnees.get("livr_adresse_2", ""),
        "Code postal livraison": donnees.get("livr_code_postal", ""),
        "Ville livraison": donnees.get("livr_ville", ""),
        "Pays": code_pays(donnees.get("livr_pays", "")),
        "Prénom contact": "",
        "Nom Contact": "",
        "Téléphone": extract_phone(donnees.get("commentaire_livraison", "")),
        "Email contact": "",
        "Commentaires livraison": clean_comment(donnees.get("commentaire_livraison", "")),
        "Nombre de palette": (
            lambda val: int(float(val.replace(',', '.'))) if val and any(c.isdigit() for c in val) else 0
        )(str(donnees.get("nb_palette", ""))),
        "Poids": donnees.get("poids", ""),
        "Référence": donnees.get("reference", ""),
        "Manutention Simple": "",
        "Manutention Avec Dépotage": "",
        "Livraison à l étage ou dans un local": "",
        "Livraison avec dispatch": "",
        "Pal. Non Std.": "",
        "Liv. avec VL": "",
        "Hayon": "",
        "Liv. avec RDV": "",
        "Message": ""
    }

# Appliquer le mapping à chaque ligne
template_data = [map_to_template(d) for d in all_data]
df = pd.DataFrame(template_data, columns=template_columns)

# Définir le dossier de résultat
result_dir = r"C:\Users\virgi\OneDrive - INAPA IPG\Documents\pdf_a_traiter\result"
os.makedirs(result_dir, exist_ok=True)
# Générer le nom du fichier avec la date du jour
from datetime import datetime
date_str = datetime.now().strftime("%d_%m_%y")
excel_filename = os.path.join(result_dir, f"sapImport_{date_str}.xlsx")
df.to_excel(excel_filename, index=False)