import anthropic
import fitz
import os
import json
import openpyxl
import tempfile
from datetime import datetime
from dotenv import load_dotenv
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse

load_dotenv()

app = FastAPI(title="Extracteur de Factures API")

# Autoriser les appels depuis Bubble.io
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

def extraire_texte_pdf(chemin_pdf):
    doc = fitz.open(chemin_pdf)
    texte = ""
    for page in doc:
        texte += page.get_text()
    return texte

def analyser_facture(texte_pdf):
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
    if "```" in texte:
        texte = texte.split("```")[1]
        if texte.startswith("json"):
            texte = texte[4:]
    return json.loads(texte)

def generer_excel(donnees):
    """Génère un fichier Excel temporaire et retourne son chemin"""
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Facture extraite"

    headers = ["Numéro facture", "Date", "Fournisseur", "Client",
               "Montant HT", "TVA", "Montant TTC"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = openpyxl.styles.Font(bold=True)

    ws.append([
        donnees.get("numero_facture", ""),
        donnees.get("date", ""),
        donnees.get("fournisseur", {}).get("nom", "") if isinstance(donnees.get("fournisseur"), dict) else donnees.get("fournisseur", ""),
        donnees.get("client", {}).get("nom", "") if isinstance(donnees.get("client"), dict) else donnees.get("client", ""),
        donnees.get("montant_ht", ""),
        donnees.get("tva", {}).get("montant", "") if isinstance(donnees.get("tva"), dict) else donnees.get("tva", ""),
        donnees.get("montant_ttc", "")
    ])

    for col in ws.columns:
        max_width = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = max_width + 4

    wb.save(tmp.name)
    return tmp.name

# ── Routes API ─────────────────────────────────────────────────

@app.get("/")
def home():
    return {"status": "ok", "message": "Extracteur de Factures API"}

@app.post("/extraire")
async def extraire(fichier: UploadFile = File(...)):
    """Reçoit un PDF, retourne les données extraites en JSON"""
    if not fichier.filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="Seuls les fichiers PDF sont acceptés")

    # Sauvegarder le PDF temporairement
    tmp_pdf = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
    contenu = await fichier.read()
    tmp_pdf.write(contenu)
    tmp_pdf.close()

    try:
        texte = extraire_texte_pdf(tmp_pdf.name)
        donnees = analyser_facture(texte)
        return {"succes": True, "donnees": donnees}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))
    finally:
        os.unlink(tmp_pdf.name)

@app.post("/extraire-et-telecharger")
async def extraire_et_telecharger(fichier: UploadFile = File(...)):
    """Reçoit un PDF, retourne un fichier Excel téléchargeable"""
    if not fichier.filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="Seuls les fichiers PDF sont acceptés")

    tmp_pdf = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
    contenu = await fichier.read()
    tmp_pdf.write(contenu)
    tmp_pdf.close()

    try:
        texte = extraire_texte_pdf(tmp_pdf.name)
        donnees = analyser_facture(texte)
        chemin_excel = generer_excel(donnees)
        return FileResponse(
            chemin_excel,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=f"facture_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))
    finally:
        os.unlink(tmp_pdf.name)