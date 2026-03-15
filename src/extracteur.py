import anthropic
import fitz  # pymupdf
import os
import json
import openpyxl
import shutil
from datetime import datetime
from dotenv import load_dotenv

# Charger la clé API depuis .env
load_dotenv()

def extraire_texte_pdf(chemin_pdf):
    """Extrait le texte brut d'un fichier PDF"""
    doc = fitz.open(chemin_pdf)
    texte = ""
    for page in doc:
        texte += page.get_text()
    return texte

def analyser_facture(texte_pdf):
    """Envoie le texte à Claude pour extraire les données structurées"""
    client = anthropic.Anthropic()
    
    message = client.messages.create(
        model="claude-opus-4-6",
        max_tokens=2048,
        messages=[
            {
                "role": "user",
                "content": f"""Analyse cette facture et extrais les informations suivantes.
                Réponds UNIQUEMENT avec un objet JSON valide, sans markdown, sans backticks, sans texte avant ou après.
                
                Champs à extraire :
                {{
                    "numero_facture": "string",
                    "date": "string",
                    "fournisseur": {{"nom": "string", "adresse": "string"}},
                    "client": {{"nom": "string", "adresse": "string"}},
                    "montant_ht": nombre,
                    "tva": {{"taux": "string", "montant": nombre}},
                    "montant_ttc": nombre,
                    "articles": [{{"description": "string", "montant": nombre}}]
                }}

                Facture :
                {texte_pdf[:3000]}"""
            }
        ]
    )
    
    texte = message.content[0].text.strip()
    # Nettoyer au cas où
    if "```" in texte:
        texte = texte.split("```")[1]
        if texte.startswith("json"):
            texte = texte[4:]
    
    return texte

def sauvegarder_excel(donnees, chemin_sortie="resultats.xlsx"):
    """Sauvegarde les données extraites dans un fichier Excel"""

    if os.path.exists(chemin_sortie):
        wb = openpyxl.load_workbook(chemin_sortie)
        ws = wb.active
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Factures"
        headers = [
            "Date traitement",
            "Fichier source",
            "Numéro facture",
            "Date facture",
            "Fournisseur",
            "Client",
            "Montant HT",
            "TVA",
            "Montant TTC"
        ]
        ws.append(headers)
        for cell in ws[1]:
            cell.font = openpyxl.styles.Font(bold=True)

    ligne = [
        datetime.now().strftime("%d/%m/%Y %H:%M"),
        donnees.get("fichier_source", ""),
        donnees.get("numero_facture", ""),
        donnees.get("date", ""),
        donnees.get("fournisseur", {}).get("nom", "") if isinstance(donnees.get("fournisseur"), dict) else donnees.get("fournisseur", ""),
        donnees.get("client", {}).get("nom", "") if isinstance(donnees.get("client"), dict) else donnees.get("client", ""),
        donnees.get("montant_ht", ""),
        donnees.get("tva", {}).get("montant", "") if isinstance(donnees.get("tva"), dict) else donnees.get("tva", ""),
        donnees.get("montant_ttc", "")
    ]
    ws.append(ligne)

    for col in ws.columns:
        max_width = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = max_width + 4

    wb.save(chemin_sortie)

def traiter_facture(chemin_pdf):
    """Traite une seule facture : PDF -> données -> Excel"""
    texte = extraire_texte_pdf(chemin_pdf)
    resultat_json = analyser_facture(texte)
    
    resultat_json = resultat_json.strip().strip("```json").strip("```").strip()
    donnees = json.loads(resultat_json)
    donnees["fichier_source"] = os.path.basename(chemin_pdf)
    
    return donnees

def traiter_batch(dossier_entree="factures_a_traiter", dossier_sortie="factures_traitees"):
    """Traite toutes les factures PDF d'un dossier"""
    
    # Lister tous les PDF du dossier
    fichiers = [f for f in os.listdir(dossier_entree) if f.lower().endswith(".pdf")]
    
    if not fichiers:
        print("Aucune facture PDF trouvée dans le dossier.")
        return
    
    print(f"📂 {len(fichiers)} facture(s) trouvée(s) à traiter\n")
    
    succes = 0
    erreurs = 0

    for fichier in fichiers:
        chemin_complet = os.path.join(dossier_entree, fichier)
        print(f"⏳ Traitement : {fichier}")
        
        try:
            donnees = traiter_facture(chemin_complet)
            sauvegarder_excel(donnees)
            
            # Déplacer la facture traitée dans le dossier de sortie
            shutil.move(chemin_complet, os.path.join(dossier_sortie, fichier))
            
            print(f"  ✅ OK — {donnees.get('fournisseur', {}).get('nom', 'Inconnu') if isinstance(donnees.get('fournisseur'), dict) else donnees.get('fournisseur', 'Inconnu')} — {donnees.get('montant_ttc', '?')}€ TTC")
            succes += 1

        except Exception as e:
            print(f"  ❌ Erreur : {e}")
            erreurs += 1

    print(f"\n🎯 Terminé ! {succes} traitée(s) avec succès, {erreurs} erreur(s)")
    print(f"📊 Résultats dans : resultats.xlsx")

# Lancement
if __name__ == "__main__":
    traiter_batch()