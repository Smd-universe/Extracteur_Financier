import streamlit as st
import openpyxl
from pypdf import PdfReader
import re
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
import io

# Configuration visuelle de la page Internet
st.set_page_config(page_title="AFG Bank - Extracteur Financier", page_icon="💼", layout="centered")

# Normalisation du texte (notre bouclier anti-casse)
def normaliser_texte(texte):
    if not texte: return ""
    texte = texte.upper()
    texte = re.sub(r'[ÉÈÊË]', 'E', texte)
    texte = re.sub(r'[ÀÂÄ]', 'A', texte)
    texte = re.sub(r'[ÎÏ]', 'I', texte)
    texte = re.sub(r'[ÔÖ]', 'O', texte)
    texte = re.sub(r'[ÙÛÜ]', 'U', texte)
    texte = texte.replace("’", "'").replace("`", "'")
    return re.sub(r'\s+', ' ', texte).strip()

# Interface Graphique (Ce que l'utilisateur voit)
st.title("💼 Système d'Extraction d'États Financiers")
st.subheader("Direction des Risques & Engagements")
st.write("Déposez les bilans au format PDF pour générer automatiquement la matrice d'analyse financière Excel.")

# Zone de glisser-déposer pour les fichiers PDF
fichiers_uploads = st.file_uploader("Sélectionnez un ou plusieurs PDF de bilans", type=["pdf"], accept_multiple_files=True)

if fichiers_uploads:
    st.success(f"📂 {len(fichiers_uploads)} fichier(s) prêt(s) pour l'analyse.")
    
    if st.button("🚀 Lancer l'extraction automatique", type="primary"):
        
        # Initialisation Excel en mémoire
        wb = openpyxl.Workbook()
        ws_data = wb.active
        ws_data.title = "Données Chiffrées"
        ws_data.append(["Entreprise / Client", "Type d'État", "Poste SYSCOHADA", "Montant Exercice N", "Montant Exercice N-1", "Variation Absolue"])
        
        ws_synth = wb.create_sheet(title="Synthèse Flash Crédit")
        ws_synth.append(["Client / Structure", "Chiffre d'Affaires N", "Résultat Net N", "Marge Nette (%)", "Statut / Alerte Risque"])
        
        # Styles visuels pro
        bleu_banque = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        police_blanche = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        bordure_fine = Border(bottom=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='E0E0E0'))
        
        for ws in [ws_data, ws_synth]:
            for col_num in range(1, ws.max_column + 1):
                c = ws.cell(row=1, column=col_num)
                c.fill = bleu_banque
                c.font = police_blanche
                c.alignment = Alignment(horizontal="center", vertical="center")
        
        REFERENTIEL_BANQUE = {
            "Chiffre d'Affaires": ("Compte de Résultat", ["CHIFFRE", "AFFAIRE"]),
            "Résultat Net": ("Compte de Résultat", ["RESULTAT NET", "BENEFICE NET"]),
            "Total Actif": ("Bilan Actif", ["TOTAL ACTIF"]),
            "Capitaux Propres": ("Bilan Passif", ["CAPITAUX PROPRES"])
        }
        
        clients_traites = set()
        
        # Traitement des fichiers en direct
        barre_progression = st.progress(0)
        for index, fichier in enumerate(fichiers_uploads):
            nom_client = fichier.name.replace(".pdf", "").replace(".PDF", "").upper()
            clients_traites.add(nom_client)
            
            reader = PdfReader(fichier)
            for page in reader.pages:
                texte_brut = page.extract_text()
                if not texte_brut: continue
                
                for ligne in texte_brut.split('\n'):
                    ligne_norm = normaliser_texte(ligne)
                    for poste, (type_etat, mots_cles) in REFERENTIEL_BANQUE.items():
                        match = False
                        if poste == "Chiffre d'Affaires":
                            if all(m in ligne_norm for m in mots_cles): match = True
                        else:
                            if any(motif in ligne_norm for motif in mots_cles): match = True
                                
                        if match:
                            blocs = re.findall(r'\b\d+[\d\s\.]*\b', ligne)
                            chiffres = [int(re.sub(r'[\s\.]', '', b)) for b in blocs if len(re.sub(r'[\s\.]', '', b)) > 3]
                            if chiffres:
                                m_n = chiffres[0]
                                m_n1 = chiffres[1] if len(chiffres) > 1 else 0
                                lig = ws_data.max_row + 1
                                ws_data.append([nom_client, type_etat, poste, m_n, m_n1, f"=D{lig}-E{lig}"])
                                break
                                
            barre_progression.progress((index + 1) / len(fichiers_uploads))
            
        # Remplissage de la synthèse
        for nom_client in clients_traites:
            lig_s = ws_synth.max_row + 1
            formule_ca = f"=SUMIFS('Données Chiffrées'!D:D, 'Données Chiffrées'!A:A, \"{nom_client}\", 'Données Chiffrées'!C:C, \"Chiffre d'Affaires\")"
            formule_rn = f"=SUMIFS('Données Chiffrées'!D:D, 'Données Chiffrées'!A:A, \"{nom_client}\", 'Données Chiffrées'!C:C, \"Résultat Net\")"
            formule_marge = f"=IF(B{lig_s}>0, C{lig_s}/B{lig_s}, 0)"
            formule_alerte = f"=IF(C{lig_s}<0, \"🛑 RISQUE : DÉFICIT\", \"✅ DOSSIER SAIN\")"
            ws_synth.append([nom_client, formule_ca, formule_rn, formule_marge, formule_alerte])
            
        # Formats financiers et tailles
        for row in ws_data.iter_rows(min_row=2, max_row=ws_data.max_row):
            for cell in row:
                cell.border = bordure_fine
                if cell.column in [4, 5, 6]: cell.number_format = '#,##0'
        for row in ws_synth.iter_rows(min_row=2, max_row=ws_synth.max_row):
            for cell in row:
                cell.border = bordure_fine
                if cell.column in [2, 3]: cell.number_format = '#,##0'
                elif cell.column == 4: cell.number_format = '0.0%'
                
        ws_synth.conditional_formatting.add(f"E2:E{ws_synth.max_row}", CellIsRule(operator='containsText', formula=['"RISQUE"'], stopIfTrue=True, fill=PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"), font=Font(color="9C0006", bold=True)))
        
        for ws in [ws_data, ws_synth]:
            for col in ws.columns:
                max_len = max(len(str(cell.value or '')) for cell in col)
                ws.column_dimensions[openpyxl.utils.get_column_letter(col[0].column)].width = max(max_len + 3, 18)
                
        # Préparation du fichier téléchargeable
        excel_data = io.BytesIO()
        wb.save(excel_data)
        excel_data.seek(0)
        
        st.balloons() # Petite animation festive de réussite !
        st.download_button(
            label="📥 Télécharger le Rapport Excel (.xlsx)",
            data=excel_data,
            file_name="rapport_bilans_automatique.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )