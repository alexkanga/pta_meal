#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PTA Maître AAEA 2026 — Assembleur principal
Charge les données et génère le fichier Excel final
"""
import sys, os
sys.path.insert(0, os.path.dirname(__file__))

# Load base styles and data
exec(open(os.path.join(os.path.dirname(__file__), 'generate_pta_base.py')).read())
# Load PTA data for all 28 members
exec(open(os.path.join(os.path.dirname(__file__), 'pta_data_1_14.py')).read())
exec(open(os.path.join(os.path.dirname(__file__), 'pta_data_15_28.py')).read())

# Merge all PTA data
ALL_PTA = {}
ALL_PTA.update(PTA_DATA_1_14)
ALL_PTA.update(PTA_DATA_15_28)

wb = openpyxl.Workbook()
ws_default = wb.active
ws_default.title = SHEET_NAMES[0]

# ============================================================
# HELPER: Write PTA individual sheet
# ============================================================
def write_info_block(ws, start_row, member):
    fields = [
        ("Nom et prénoms", member["name"]),
        ("Poste", member["poste"]),
        ("Direction / unité", member["direction"]),
        ("Supérieur hiérarchique", member["superior"]),
        ("Période du PTA", "Avril – Décembre 2026"),
        ("Rôle principal du poste", member["activities"]),
        ("Axes stratégiques principalement concernés", member["axes"]),
        ("Domaines ACBF principalement concernés", member["acbf"]),
    ]
    for i, (label, value) in enumerate(fields):
        r = start_row + i
        c1 = ws.cell(row=r, column=1, value=label)
        c1.font = FONT_BODY_BOLD; c1.fill = FILL_LIGHT_BLUE; c1.alignment = ALIGN_LEFT; c1.border = THIN_BORDER
        c2 = ws.cell(row=r, column=2, value=value)
        c2.font = FONT_BODY; c2.alignment = ALIGN_LEFT_TOP; c2.border = THIN_BORDER
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=10)
    return start_row + len(fields) + 1

def write_pta_sheet(ws, member_code, member_info, activities):
    ws.title = member_info["sheet"]
    # Title
    write_title(ws, 1, 1, f"PTA INDIVIDUEL — {member_info['name']}", 10)
    ws.cell(row=1, column=1).font = FONT_TITLE
    # Info block
    data_start = write_info_block(ws, 3, member_info)
    # Headers
    header_row = data_start
    for ci, col_name in enumerate(PTA_COLS, 1):
        ws.cell(row=header_row, column=ci, value=col_name)
    apply_header(ws, header_row, len(PTA_COLS))
    ws.auto_filter.ref = f"A{header_row}:{get_column_letter(len(PTA_COLS))}{header_row + len(activities)}"
    ws.freeze_panes = f"A{header_row + 1}"
    # Data rows
    for ai, act in enumerate(activities):
        r = header_row + 1 + ai
        vals = [act.get("no",""), act["code"], act["axe_principal"], act["axes_secondaires"],
                act["domaine_acbf"], act["livrable_acbf"], act["objectif_annuel"], act["activite"],
                act["taches_detaillees"], act["livrable_attendu"], act["responsable"],
                act["contributeurs"], act["validateur"], act["date_debut"], act["date_fin"],
                act["duree"], act["priorite"], act["indicateur"], act["source_verification"],
                act["statut"], act["taux_avancement"], act["risque"], act["commentaires"]]
        for ci, v in enumerate(vals, 1):
            ws.cell(row=r, column=ci, value=v)
        apply_data_row(ws, r, len(PTA_COLS), alt=(ai % 2 == 1))
        # Status formatting
        status_cell = ws.cell(row=r, column=20)
        if status_cell.value in STATUS_FILLS:
            status_cell.fill = STATUS_FILLS[status_cell.value]
            status_cell.font = STATUS_FONTS.get(status_cell.value, FONT_BODY)
        # Date formatting
        for dc in [14, 15]:
            c = ws.cell(row=r, column=dc)
            if isinstance(c.value, datetime.date):
                c.number_format = 'DD/MM/YYYY'
        # Center some columns
        for cc in [1, 2, 3, 5, 16, 17, 20, 21]:
            ws.cell(row=r, column=cc).alignment = ALIGN_CENTER
    # Column widths
    set_widths(ws, {1:5, 2:8, 3:18, 4:18, 5:12, 6:25, 7:30, 8:35, 9:40, 10:30, 11:22, 12:28, 13:22, 14:12, 15:12, 16:10, 17:10, 18:35, 19:30, 20:14, 21:12, 22:30, 23:25})
    # Row heights
    ws.row_dimensions[header_row].height = 30
    for ai in range(len(activities)):
        ws.row_dimensions[header_row + 1 + ai].height = 60

print("Writing reference sheets...")

# ============================================================
# SHEET 1: RÉFÉRENTIEL ACBF
# ============================================================
ws = wb[SHEET_NAMES[0]]
write_title(ws, 1, 1, "RÉFÉRENTIEL ACBF — AAEA 2026", 10)
ws.cell(row=2, column=1, value="Référentiel des domaines et livrables ACBF pour l'accompagnement institutionnel").font = FONT_SUBTITLE
acbf_headers = ["ID domaine ACBF", "Domaine ACBF", "ID livrable ACBF", "Livrable demandé", "Description courte", "Direction principalement concernée", "Poste principalement concerné", "Priorité", "Statut de disponibilité", "Commentaires"]
for ci, h in enumerate(acbf_headers, 1):
    ws.cell(row=4, column=ci, value=h)
apply_header(ws, 4, len(acbf_headers))
ws.freeze_panes = "A5"
ws.auto_filter.ref = f"A4:{get_column_letter(len(acbf_headers))}4"

row = 5
for domain_id, domain_name, livrables in ACBF_DATA:
    for li, (lid, lname, ldesc, direction, poste, prio, statut) in enumerate(livrables):
        vals = [domain_id, domain_name if li == 0 else "", lid, lname, ldesc, direction, poste, prio, statut, ""]
        for ci, v in enumerate(vals, 1):
            ws.cell(row=row, column=ci, value=v)
        apply_data_row(ws, row, len(acbf_headers), alt=(row % 2 == 0))
        if li > 0:
            ws.cell(row=row, column=1).fill = FILL_WHITE
            ws.cell(row=row, column=2).fill = FILL_WHITE
        # Status color
        sc = ws.cell(row=row, column=9)
        if sc.value == "Disponible": sc.fill = FILL_GREEN; sc.font = FONT_GREEN
        elif sc.value in ("En cours", "À mettre à jour", "À actualiser"): sc.fill = FILL_ORANGE; sc.font = FONT_ORANGE
        elif sc.value == "À produire": sc.fill = FILL_GOLD
        elif sc.value == "Non disponible": sc.fill = FILL_RED; sc.font = FONT_RED
        row += 1

set_widths(ws, {1:14, 2:40, 3:12, 4:45, 5:50, 6:30, 7:25, 8:10, 9:18, 10:25})

# ============================================================
# SHEET 2: RÉFÉRENTIEL AXES STRATÉGIQUES
# ============================================================
ws = wb.create_sheet(SHEET_NAMES[1])
write_title(ws, 1, 1, "RÉFÉRENTIEL AXES STRATÉGIQUES — AAEA 2026-2030", 7)
ws.cell(row=2, column=1, value="Plan stratégique AAEA 2026-2030").font = FONT_SUBTITLE
axe_headers = ["Code axe", "Intitulé de l'axe", "Description synthétique", "Résultats attendus", "Indicateurs stratégiques possibles", "Directions principalement concernées", "Commentaires"]
for ci, h in enumerate(axe_headers, 1):
    ws.cell(row=4, column=ci, value=h)
apply_header(ws, 4, len(axe_headers))
ws.freeze_panes = "A5"
for ai, (code, titre, desc, resultats, indicateurs, directions) in enumerate(STRATEGIC_AXES):
    r = 5 + ai
    for ci, v in enumerate([code, titre, desc, resultats, indicateurs, directions, ""], 1):
        ws.cell(row=r, column=ci, value=v)
    apply_data_row(ws, r, len(axe_headers), alt=(ai % 2 == 1))
    ws.row_dimensions[r].height = 80
set_widths(ws, {1:10, 2:35, 3:55, 4:50, 5:50, 6:30, 7:20})

# ============================================================
# SHEET 3: RÉFÉRENTIEL ÉQUIPE AAEA
# ============================================================
ws = wb.create_sheet(SHEET_NAMES[2])
write_title(ws, 1, 1, "RÉFÉRENTIEL ÉQUIPE AAEA — AVRIL 2026", 12)
ws.cell(row=2, column=1, value="Liste des 28 membres de l'équipe AAEA").font = FONT_SUBTITLE
eq_headers = ["N°", "Code PTA", "Nom et prénoms", "Poste", "Direction / unité", "Supérieur hiérarchique", "Rattachement fonctionnel", "Activités principales selon organigramme", "Domaines ACBF associés", "Axes stratégiques principaux", "Feuille PTA correspondante", "Commentaires"]
for ci, h in enumerate(eq_headers, 1):
    ws.cell(row=4, column=ci, value=h)
apply_header(ws, 4, len(eq_headers))
ws.freeze_panes = "A5"
for mi, m in enumerate(TEAM):
    r = 5 + mi
    vals = [m["no"], m["code"], m["name"], m["poste"], m["direction"], m["superior"],
            m.get("attachment",""), m["activities"], m["acbf"], m["axes"], m["sheet"], ""]
    for ci, v in enumerate(vals, 1):
        ws.cell(row=r, column=ci, value=v)
    apply_data_row(ws, r, len(eq_headers), alt=(mi % 2 == 1))
    # Block color
    block_fill = FILL_LIGHT_BLUE if m["block"] == "A" else (FILL_GOLD if m["block"] == "B" else FILL_LIGHT_GRAY)
    ws.cell(row=r, column=5).fill = block_fill
    ws.row_dimensions[r].height = 50
set_widths(ws, {1:5, 2:10, 3:25, 4:35, 5:40, 6:25, 7:25, 8:50, 9:15, 10:25, 11:30, 12:20})

# ============================================================
# SHEET 4: MATRICE RACI INSTITUTIONNELLE
# ============================================================
ws = wb.create_sheet(SHEET_NAMES[3])
write_title(ws, 1, 1, "MATRICE RACI INSTITUTIONNELLE — AAEA 2026", 12)
ws.cell(row=2, column=1, value="Responsabilités ACBF par poste et livrable").font = FONT_SUBTITLE
raci_headers = ["ID livrable ACBF", "Domaine ACBF", "Livrable ACBF", "Axe stratégique principal", "Responsable principal (R)", "Autorité / validateur (A)", "Contributeur(s) (C)", "Informé(s) (I)", "Niveau de priorité", "Échéance indicative", "Source de vérification attendue", "Commentaires"]
for ci, h in enumerate(raci_headers, 1):
    ws.cell(row=4, column=ci, value=h)
apply_header(ws, 4, len(raci_headers))
ws.freeze_panes = "A5"

# RACI assignments per ACBF domain
RACI_DATA = [
    # (ID, Domain, Livrable, Axe, R, A, C, I, Priority, Echeance, Source)
    ("1.1","Governance","Constitutive documents","AXE 4","CONF","Directeur Exécutif","ADX","DAF, DSMP","Haute","Avril 2026","Documents validés archivés",""),
    ("1.2","Governance","Governance manual","AXE 4","CONF","Directeur Exécutif","DEX, MEAL","DAF, DSMP","Haute","Juin 2026","Document validé",""),
    ("1.3","Governance","Board members list","AXE 4","CONF","Directeur Exécutif","ADX","DAF","Haute","Avril 2026","Liste actualisée",""),
    ("1.4","Governance","Board meeting minutes","AXE 4","ADX","Directeur Exécutif","CONF","DSMP, DAF","Haute","Continu","PV signés archivés",""),
    ("1.5","Governance","Org structure chart","AXE 4","CONF","Directeur Exécutif","RH, DSMP","DAF","Haute","Avril 2026","Organigramme validé",""),
    ("1.6","Governance","Organizational policies","AXE 4","CONF","Directeur Exécutif","DEX, MEAL","DAF, DSMP","Haute","Septembre 2026","Documents validés","À compléter"),
    ("2.1","Strategic Planning","Strategic Plan","AXE 4","DEX","Conseil de Direction","CONF, MEAL, DSMP, DAF","Tous","Haute","Disponible","Document validé",""),
    ("2.2","Strategic Planning","Annual Work Plans","AXE 4","CONF","Directeur Exécutif","DSMP, DAF, MEAL","Tous","Haute","Avril 2026","PTA validés",""),
    ("2.3","Strategic Planning","Annual performance reports","AXE 4","CONF","Directeur Exécutif","MEAL, DSMP, DAF","Tous","Haute","Décembre 2026","Rapports produits",""),
    ("2.4","Strategic Planning","Theory of Change","AXE 5","MEAL","Directeur Exécutif","DSMP, CONF","DAF","Moyenne","Juin 2026","Document validé",""),
    ("2.5","Strategic Planning","Partnership strategy","AXE 3","DSMP","Directeur Exécutif","CONF, COM, SPON","DAF","Moyenne","Septembre 2026","Document validé",""),
    ("3.1","Program Management","List programs/projects","AXE 3","DSMP","Directeur Exécutif","CONF, MEAL, ASS, EAU, GEN","DAF, COM","Haute","Mai 2026","Liste actualisée",""),
    ("3.2","Program Management","Project proposals","AXE 3","DSMP","Directeur Exécutif","ASS, EAU, GEN, MEAL, FIN","CONF, COM","Haute","Continu","Fichiers propositions",""),
    ("3.3","Program Management","Project performance reports","AXE 1","MEAL","DSMP","ASS, EAU, GEN, FIN","DEX, CONF","Haute","Trimestriel","Rapports validés",""),
    ("3.4","Program Management","Monitoring tools/dashboards","AXE 5","MEAL","Directeur Exécutif","NUM, CONF, DSMP","DAF","Haute","Juin 2026","Outils opérationnels",""),
    ("3.5","Program Management","Program SOPs","AXE 4","CONF","DSMP","MEAL, ASS, EAU","DAF, DEX","Moyenne","Septembre 2026","Document validé",""),
    ("4.1","MEAL","MEAL policy/framework","AXE 4","MEAL","Directeur Exécutif","CONF, NUM, DSMP","DAF, COM","Haute","Juin 2026","Document validé",""),
    ("4.2","MEAL","MEAL plans for projects","AXE 5","MEAL","DSMP","CONF, ASS, EAU, GEN","DAF, DEX","Haute","Juillet 2026","Plans validés",""),
    ("4.3","MEAL","Evaluation reports","AXE 5","MEAL","DSMP","CONF, NUM","ASS, EAU, GEN","Moyenne","Décembre 2026","Rapports validés",""),
    ("4.4","MEAL","Learning agenda/KM guidelines","AXE 5","KNOW","DSMP","MEAL, CONF, COM","ASS, EAU, GEN","Moyenne","Août 2026","Document validé",""),
    ("4.5","MEAL","Data quality procedures","AXE 5","MEAL","Directeur Exécutif","NUM, CONF, DSMP","DAF","Haute","Juin 2026","Document validé",""),
    ("5.1","HR & Leadership","HR policy manual","AXE 4","RH","DAF","CONF, ARH","DEX","Haute","Mai 2026","Document validé",""),
    ("5.2","HR & Leadership","Staff list","AXE 4","RH","DAF","ARH","DEX, CONF","Haute","Avril 2026","Liste actualisée",""),
    ("5.3","HR & Leadership","Job descriptions","AXE 4","RH","DAF","ARH, CONF","DEX","Haute","Mai 2026","Fiches validées",""),
    ("5.4","HR & Leadership","Performance appraisal tools","AXE 4","RH","DAF","ARH, CONF","DEX","Moyenne","Septembre 2026","Outils validés",""),
    ("5.5","HR & Leadership","Training records","AXE 1","ARH","RH","DAF","DEX, CONF","Moyenne","Décembre 2026","Registre actualisé",""),
    ("5.6","HR & Leadership","Culture surveys","AXE 4","RH","DAF","CONF, MEAL","DEX","Basse","Octobre 2026","Rapport d'enquête",""),
    ("6.1","Financial Mgmt","Audited financial statements","AXE 4","FIN","DAF","Directeur Exécutif","TRES, ACF, LOG, CONF","DAF, DEX","Haute","Mars 2027","Rapports audités",""),
    ("6.2","Financial Mgmt","Budgets","AXE 4","FIN","DAF","Directeur Exécutif","TRES, DSMP","DEX, CONF","Haute","Janvier 2026","Documents validés",""),
    ("6.3","Financial Mgmt","Financial management policy","AXE 4","FIN","DAF","Directeur Exécutif","TRES, ACF, CONF","DSMP","Haute","Mai 2026","Document validé",""),
    ("6.4","Financial Mgmt","Procurement policy","AXE 4","LOG","DAF","FIN, CONF","DSMP, DEX","Haute","Disponible","Document validé",""),
    ("6.5","Financial Mgmt","Internal audit reports","AXE 4","FIN","DAF","Directeur Exécutif","CONF, LOG","DSMP","Moyenne","Décembre 2026","Rapports produits",""),
    ("6.6","Financial Mgmt","Compliance certificates","AXE 4","FIN","DAF","Directeur Exécutif","LOG","DEX, CONF","Haute","Continu","Certificats à jour",""),
    ("7.1","Admin & Ops","Operations manual","AXE 4","DAF","Directeur Exécutif","CONF, LOG, RH, FIN","DSMP, DEX","Haute","Disponible","Document validé",""),
    ("7.2","Admin & Ops","Procurement records","AXE 4","LOG","DAF","FIN, CONF","DSMP","Moyenne","Continu","Registres à jour",""),
    ("7.3","Admin & Ops","Asset register","AXE 4","LOG","DAF","CLOG, FIN","CONF, DEX","Haute","Juin 2026","Registre actualisé",""),
    ("7.4","Admin & Ops","Fleet management guidelines","AXE 4","LOG","DAF","CLOG, ARH, CONF","DEX","Moyenne","Septembre 2026","Document validé",""),
    ("7.5","Admin & Ops","Risk register","AXE 4","CONF","Directeur Exécutif","MEAL, LOG, FIN, DAF","DSMP","Haute","Septembre 2026","Registre actualisé",""),
    ("8.1","ICT","ICT policy","AXE 5","NUM","Directeur Exécutif","MEAL, CONF","DAF, DSMP","Haute","Disponible","Document validé",""),
    ("8.2","ICT","Digital systems list","AXE 5","NUM","Directeur Exécutif","MEAL, CONF","DAF, DSMP","Haute","Disponible","Liste mise à jour",""),
    ("8.3","ICT","Cybersecurity guidelines","AXE 5","NUM","Directeur Exécutif","CONF","DAF, DSMP, DEX","Haute","Disponible","Document validé",""),
    ("8.4","ICT","ICT infrastructure inventory","AXE 5","NUM","DAF","CONF","DEX, MEAL","Moyenne","Juin 2026","Inventaire actualisé",""),
    ("8.5","ICT","Website analytics","AXE 5","NUM","COM","CONF, MEAL","DSMP, DEX","Moyenne","Trimestriel","Rapports produits",""),
    ("9.1","Communications","Communication strategy","AXE 2","COM","Directeur Exécutif","DSMP, CONF, NUM","DAF, DEX","Haute","Disponible","Document validé",""),
    ("9.2","Communications","Advocacy strategy","AXE 3","COM","Directeur Exécutif","DSMP, CONF, GEN","DAF, DEX","Haute","Disponible","Document validé",""),
    ("9.3","Communications","Branding guidelines","AXE 2","COM","Directeur Exécutif","NUM","DSMP, DEX","Moyenne","Disponible","Document validé",""),
    ("9.4","Communications","Newsletter/publications samples","AXE 2","COM","DSMP","DEX, CONF","DAF, NUM","Moyenne","Continu","Fichiers échantillons",""),
    ("9.5","Communications","Social media analytics","AXE 2","COM","Directeur Exécutif","NUM, MEAL","DSMP, DEX","Moyenne","Trimestriel","Rapports produits",""),
    ("10.1","Membership","Membership policy","AXE 2","MEMB","DSMP","Directeur Exécutif","ASM, MEAL, NUM","DAF, CONF","Haute","Disponible","Document validé",""),
    ("10.2","Membership","Updated membership list","AXE 2","MEMB","DSMP","Directeur Exécutif","ASM, NUM, MEAL, FIN","DAF, CONF","Haute","Mensuel","Base de données actualisée",""),
    ("10.3","Membership","Membership benefits","AXE 2","MEMB","DSMP","Directeur Exécutif","ASM, COM, SPON","DAF, CONF","Haute","Disponible","Document validé",""),
    ("10.4","Membership","Member engagement records","AXE 2","MEMB","DSMP","ASM, MEAL, COM","DEX, CONF, FIN","Moyenne","Trimestriel","Registres actualisés",""),
    ("10.5","Membership","Stakeholder engagement map","AXE 3","DSMP","Directeur Exécutif","MEMB, CONF, COM","DAF","Moyenne","Septembre 2026","Document validé",""),
    ("11.1","Sustainability","Resource mobilization strategy","AXE 3","DSMP","Directeur Exécutif","CONF, COM, SPON, FIN","DAF, DEX","Haute","Disponible","Document validé",""),
    ("11.2","Sustainability","Donor mapping","AXE 3","DSMP","Directeur Exécutif","FIN, CONF","DAF, DEX","Moyenne","Juin 2026","Document validé",""),
    ("11.3","Sustainability","Grant proposals","AXE 3","DSMP","Directeur Exécutif","ASS, EAU, GEN, MEAL, FIN, KNOW","DAF, CONF","Haute","Continu","Fichiers propositions",""),
    ("11.4","Sustainability","Donor engagement records","AXE 3","DSMP","Directeur Exécutif","ASPP, FIN","DAF, CONF","Moyenne","Décembre 2026","Registres actualisés",""),
    ("11.5","Sustainability","Financial sustainability plan","AXE 4","DEX","Conseil de Direction","DAF, DSMP, FIN, CONF","Tous","Haute","Décembre 2026","Document validé",""),
    ("12.1","Legal","Proof of legal registration","AXE 4","DAF","Directeur Exécutif","FIN, CONF","DEX","Haute","Disponible","Document officiel",""),
    ("12.2","Legal","Annual statutory filings","AXE 4","FIN","DAF","CONF","DEX","Moyenne","Continu","Déclarations à jour",""),
    ("12.3","Legal","Insurance certificates","AXE 4","LOG","DAF","FIN","DEX, CONF","Basse","Décembre 2026","Certificats à jour",""),
    ("12.4","Legal","Partnership agreements / MoUs","AXE 3","DEX","Conseil de Direction","DSMP, CONF, FIN, ADX","DAF, ASPP","Haute","Continu","Accords signés",""),
    ("12.5","Legal","Licenses and regulatory","AXE 4","DAF","Directeur Exécutif","FIN, CONF","DEX","Haute","Disponible","Documents à jour",""),
    ("13.1","Research & KM","KM Project Document","AXE 5","KNOW","DSMP","CONF, MEAL","COM, NUM, DEX","Moyenne","Disponible","Document validé",""),
    ("13.2","Research & KM","KM Strategy Document","AXE 5","KNOW","DSMP","CONF, MEAL, COM","NUM, DEX","Moyenne","Disponible","Document validé",""),
    ("13.3","Research & KM","Research programs","AXE 1","KNOW","DSMP","ASS, EAU, GEN, CONF, MEAL","COM, DEX","Moyenne","Septembre 2026","Documents validés",""),
    ("13.4","Research & KM","FIUWA documents","AXE 1","KNOW","DSMP","CONF","ASS, EAU, GEN","Basse","Disponible","Documents disponibles",""),
    ("14.1","Optional","Satisfaction surveys","AXE 5","MEAL","Directeur Exécutif","RH, COM, MEMB, CONF","DSMP, DAF","Basse","Octobre 2026","Rapports produits",""),
    ("14.2","Optional","Risk assessments","AXE 4","CONF","Directeur Exécutif","MEAL, LOG, FIN","DSMP, DAF, DEX","Moyenne","Novembre 2026","Document validé",""),
    ("14.3","Optional","Gender and inclusion policy","AXE 1","GEN","DSMP","Directeur Exécutif","CONF, MEAL, COM","DAF, DEX","Moyenne","Disponible","Document validé",""),
    ("14.4","Optional","Security policy","AXE 4","DAF","Directeur Exécutif","CONF, LOG","DSMP, DEX, FIN","Basse","Décembre 2026","Document validé",""),
    ("14.5","Optional","Benchmarking reports","AXE 2","CONF","Directeur Exécutif","MEAL, ASS, EAU, NUM","DSMP, DAF","Basse","Novembre 2026","Rapports produits",""),
]

for ri, raci_row in enumerate(RACI_DATA):
    r = 5 + ri
    for ci, v in enumerate(raci_row, 1):
        ws.cell(row=r, column=ci, value=v)
    apply_data_row(ws, r, len(raci_headers), alt=(ri % 2 == 1))
    # Color R, A, C, I cells
    ws.cell(row=r, column=5).fill = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")  # R blue
    ws.cell(row=r, column=6).fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")  # A red
    ws.cell(row=r, column=7).fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")  # C green
    ws.cell(row=r, column=8).fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")  # I gold

set_widths(ws, {1:12, 2:22, 3:30, 4:18, 5:28, 6:28, 7:35, 8:30, 9:12, 10:18, 11:25, 12:20})
ws.row_dimensions[4].height = 30

print("Sheets 1-4 done. Writing individual PTA sheets...")

# ============================================================
# SHEETS 8-35: PTA INDIVIDUELS
# ============================================================
for mi, member in enumerate(TEAM):
    code = member["code"]
    activities = ALL_PTA.get(code, [])
    ws = wb.create_sheet(member["sheet"])
    write_pta_sheet(ws, code, member, activities)

print(f"Individual PTA sheets done: {len(TEAM)} sheets, total activities: {sum(len(ALL_PTA[c]) for c in ALL_PTA)}")

# ============================================================
# SHEET 5: PTA CONSOLIDÉ
# ============================================================
print("Writing PTA consolidé...")
ws = wb.create_sheet(SHEET_NAMES[4])
write_title(ws, 1, 1, "PTA CONSOLIDÉ AAEA — AVRIL À DÉCEMBRE 2026", 10)
ws.cell(row=2, column=1, value=f"Consolidation de {sum(len(ALL_PTA[c]) for c in ALL_PTA)} activités issues des 28 PTA individuels").font = FONT_SUBTITLE
for ci, h in enumerate(CONSOL_COLS, 1):
    ws.cell(row=4, column=ci, value=h)
apply_header(ws, 4, len(CONSOL_COLS))
ws.freeze_panes = "A5"

row = 5
global_no = 0
for member in TEAM:
    code = member["code"]
    activities = ALL_PTA.get(code, [])
    for act in activities:
        global_no += 1
        vals = [global_no, act["code"], member["name"], member["poste"], member["direction"],
                act["axe_principal"], act["axes_secondaires"], act["domaine_acbf"],
                act["livrable_acbf"], act["objectif_annuel"], act["activite"],
                act["taches_detaillees"], act["livrable_attendu"], act["contributeurs"],
                act["validateur"], act["date_debut"], act["date_fin"], act["duree"],
                act["priorite"], act["indicateur"], act["source_verification"],
                act["statut"], act["taux_avancement"], act["risque"], act["commentaires"]]
        for ci, v in enumerate(vals, 1):
            ws.cell(row=row, column=ci, value=v)
        apply_data_row(ws, row, len(CONSOL_COLS), alt=(row % 2 == 0))
        # Status
        sc = ws.cell(row=row, column=22)
        if sc.value in STATUS_FILLS:
            sc.fill = STATUS_FILLS[sc.value]; sc.font = STATUS_FONTS.get(sc.value, FONT_BODY)
        # Date format
        for dc in [16, 17]:
            c = ws.cell(row=row, column=dc)
            if isinstance(c.value, datetime.date): c.number_format = 'DD/MM/YYYY'
        for cc in [1, 2, 6, 8, 18, 19, 22, 23]: ws.cell(row=row, column=cc).alignment = ALIGN_CENTER
        ws.row_dimensions[row].height = 55
        row += 1

last_data_row = row - 1
ws.auto_filter.ref = f"A4:{get_column_letter(len(CONSOL_COLS))}{last_data_row}"
set_widths(ws, {1:5, 2:8, 3:22, 4:30, 5:35, 6:18, 7:18, 8:12, 9:25, 10:30, 11:35, 12:40, 13:30, 14:28, 15:22, 16:12, 17:12, 18:10, 19:10, 20:35, 21:30, 22:14, 23:12, 24:30, 25:25})

# ============================================================
# SHEET 6: GANTT CONSOLIDÉ
# ============================================================
print("Writing Gantt consolidé...")
ws = wb.create_sheet(SHEET_NAMES[5])
write_title(ws, 1, 1, "GANTT CONSOLIDÉ AAEA — AVRIL À DÉCEMBRE 2026", 10)
for ci, h in enumerate(GANTT_COLS, 1):
    ws.cell(row=3, column=ci, value=h)
apply_header(ws, 3, len(GANTT_COLS))
ws.freeze_panes = "A4"

row = 4
for member in TEAM:
    code = member["code"]
    activities = ALL_PTA.get(code, [])
    for act in activities:
        ws.cell(row=row, column=1, value=act["no"])
        ws.cell(row=row, column=2, value=act["code"])
        ws.cell(row=row, column=3, value=act["responsable"])
        ws.cell(row=row, column=4, value=act["activite"])
        ws.cell(row=row, column=5, value=act["date_debut"])
        ws.cell(row=row, column=6, value=act["date_fin"])
        ws.cell(row=row, column=7, value=act["duree"])
        ws.cell(row=row, column=8, value=act["statut"])
        ws.cell(row=row, column=9, value=act["priorite"])
        # Date format
        for dc in [5, 6]:
            c = ws.cell(row=row, column=dc)
            if isinstance(c.value, datetime.date): c.number_format = 'DD/MM/YYYY'
        # Status formatting
        sc = ws.cell(row=row, column=8)
        if sc.value in STATUS_FILLS: sc.fill = STATUS_FILLS[sc.value]; sc.font = STATUS_FONTS.get(sc.value, FONT_BODY)
        # Gantt cells
        d_start = act["date_debut"]
        d_end = act["date_fin"]
        for mi, (yr, mo) in enumerate(MONTH_DATES):
            col = 10 + mi
            # Check if activity spans this month
            month_start = datetime.date(yr, mo, 1)
            if mo == 12: month_end = datetime.date(yr, mo, 31)
            else: month_end = datetime.date(yr, mo+1, 1) - datetime.timedelta(days=1)
            if d_start <= month_end and d_end >= month_start:
                gc = ws.cell(row=row, column=col, value="X")
                gc.fill = FILL_GANTT
                gc.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
                gc.alignment = ALIGN_CENTER
                gc.border = THIN_BORDER
        apply_data_row(ws, row, len(GANTT_COLS), alt=(row % 2 == 0))
        # Re-apply Gantt cells on top (they were overwritten)
        for mi, (yr, mo) in enumerate(MONTH_DATES):
            col = 10 + mi
            gc = ws.cell(row=row, column=col)
            if gc.value == "X":
                gc.fill = FILL_GANTT; gc.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
        for cc in [1, 2, 7, 8, 9]: ws.cell(row=row, column=cc).alignment = ALIGN_CENTER
        ws.row_dimensions[row].height = 40
        row += 1

last_gantt_row = row - 1
ws.auto_filter.ref = f"A3:{get_column_letter(len(GANTT_COLS))}{last_gantt_row}"
set_widths(ws, {1:5, 2:8, 3:22, 4:35, 5:12, 6:12, 7:8, 8:14, 9:10})
for mi in range(9):
    ws.column_dimensions[get_column_letter(10+mi)].width = 10

# ============================================================
# SHEET 7: TABLEAU DE BORD DE SUIVI
# ============================================================
print("Writing Tableau de bord...")
ws = wb.create_sheet(SHEET_NAMES[6])
write_title(ws, 1, 1, "TABLEAU DE BORD DE SUIVI — AAEA 2026", 8)
ws.cell(row=2, column=1, value="Synthèse globale du suivi des activités PTA").font = FONT_SUBTITLE

# Section A: Global indicators
ws.cell(row=4, column=1, value="A. INDICATEURS GLOBAUX").font = Font(name="Calibri", size=12, bold=True, color=DARK_BLUE)
kpi_labels = [
    "Nombre total d'activités PTA",
    "Nombre d'activités non démarrées",
    "Nombre d'activités en cours",
    "Nombre d'activités terminées",
    "Nombre d'activités en retard",
    "Nombre d'activités suspendues",
    "Nombre d'activités à reprogrammer",
    "Taux global d'avancement (%)",
    "Nombre de livrables ACBF couverts",
    "Nombre de livrables ACBF non couverts",
    "Nombre d'activités par AXE 1 (Renforcement des capacités)",
    "Nombre d'activités par AXE 2 (Services aux membres)",
    "Nombre d'activités par AXE 3 (Partenariats)",
    "Nombre d'activités par AXE 4 (Gouvernance)",
    "Nombre d'activités par AXE 5 (Données/Numérique)",
    "Nombre d'activités — Cabinet DEx",
    "Nombre d'activités — DSMP",
    "Nombre d'activités — DAF",
    "Nombre d'activités — Priorité Haute",
    "Nombre d'activités — Priorité Moyenne",
    "Nombre d'activités — Priorité Basse",
]

total_acts = sum(len(ALL_PTA[c]) for c in ALL_PTA)
# Compute stats
axe_counts = {"AXE 1": 0, "AXE 2": 0, "AXE 3": 0, "AXE 4": 0, "AXE 5": 0, "": 0}
dir_counts = {"Cabinet Direction Exécutive": 0, "Direction des Services aux Membres et des Programmes": 0, "Direction Administrative et Financière": 0}
prio_counts = {"Haute": 0, "Moyenne": 0, "Basse": 0}
status_counts = {"Non démarré": 0, "En cours": 0, "Réalisé": 0, "En retard": 0, "Suspendu": 0, "À reprogrammer": 0}

for code, acts in ALL_PTA.items():
    member = next((m for m in TEAM if m["code"] == code), None)
    if not member: continue
    for act in acts:
        axe_counts[act["axe_principal"]] = axe_counts.get(act["axe_principal"], 0) + 1
        dir_counts[member["direction"]] = dir_counts.get(member["direction"], 0) + 1
        prio_counts[act["priorite"]] = prio_counts.get(act["priorite"], 0) + 1
        status_counts[act["statut"]] = status_counts.get(act["statut"], 0) + 1

total_acbf_livrables = sum(len(livs) for _, _, livs in ACBF_DATA)
kpi_values = [
    total_acts, status_counts["Non démarré"], status_counts["En cours"], status_counts["Réalisé"],
    status_counts["En retard"], status_counts["Suspendu"], status_counts["À reprogrammer"], 0,
    total_acbf_livrables, 0, axe_counts["AXE 1"], axe_counts["AXE 2"], axe_counts["AXE 3"],
    axe_counts["AXE 4"], axe_counts["AXE 5"],
    dir_counts["Cabinet Direction Exécutive"], dir_counts["Direction des Services aux Membres et des Programmes"],
    dir_counts["Direction Administrative et Financière"],
    prio_counts["Haute"], prio_counts["Moyenne"], prio_counts["Basse"],
]

ind_headers = ["Indicateur", "Valeur"]
for ci, h in enumerate(ind_headers, 1):
    ws.cell(row=5, column=ci, value=h)
apply_header(ws, 5, 2)

for ki, (label, value) in enumerate(zip(kpi_labels, kpi_values)):
    r = 6 + ki
    c1 = ws.cell(row=r, column=1, value=label)
    c1.font = FONT_BODY_BOLD; c1.alignment = ALIGN_LEFT; c1.border = THIN_BORDER
    c1.fill = FILL_LIGHT_BLUE if ki % 2 == 0 else FILL_WHITE
    c2 = ws.cell(row=r, column=2, value=value)
    c2.font = Font(name="Calibri", size=11, bold=True, color=MED_BLUE)
    c2.alignment = ALIGN_CENTER; c2.border = THIN_BORDER
    c2.fill = FILL_LIGHT_BLUE if ki % 2 == 0 else FILL_WHITE

# Section B: Avancement par direction
sec_b_row = 6 + len(kpi_labels) + 2
ws.cell(row=sec_b_row, column=1, value="B. AVANCEMENT PAR DIRECTION").font = Font(name="Calibri", size=12, bold=True, color=DARK_BLUE)
dir_headers = ["Direction", "Nombre d'activités", "Non démarrées", "En cours", "Réalisées", "En retard", "Taux d'avancement"]
for ci, h in enumerate(dir_headers, 1):
    ws.cell(row=sec_b_row+1, column=ci, value=h)
apply_header(ws, sec_b_row+1, 7)

di = 0
for dir_name, dir_count in dir_counts.items():
    r = sec_b_row + 2 + di
    dir_status = {"Non démarré": 0, "En cours": 0, "Réalisé": 0, "En retard": 0}
    for code, acts in ALL_PTA.items():
        member = next((m for m in TEAM if m["code"] == code), None)
        if member and member["direction"] == dir_name:
            for act in acts:
                dir_status[act["statut"]] = dir_status.get(act["statut"], 0) + 1
    vals = [dir_name, dir_count, dir_status["Non démarré"], dir_status["En cours"], dir_status["Réalisé"], dir_status["En retard"], "0%"]
    for ci, v in enumerate(vals, 1):
        ws.cell(row=r, column=ci, value=v)
    apply_data_row(ws, r, 7, alt=(di % 2 == 1))
    di += 1

# Section C: Avancement par axe stratégique
sec_c_row = sec_b_row + 2 + di + 2
ws.cell(row=sec_c_row, column=1, value="C. AVANCEMENT PAR AXE STRATÉGIQUE").font = Font(name="Calibri", size=12, bold=True, color=DARK_BLUE)
axe_headers = ["Axe stratégique", "Nombre d'activités", "Non démarrées", "En cours", "Réalisées", "En retard"]
for ci, h in enumerate(axe_headers, 1):
    ws.cell(row=sec_c_row+1, column=ci, value=h)
apply_header(ws, sec_c_row+1, 6)

ai = 0
for axe_name in ["AXE 1 — Renforcement des capacités", "AXE 2 — Services aux membres", "AXE 3 — Partenariats", "AXE 4 — Gouvernance", "AXE 5 — Données/Numérique"]:
    r = sec_c_row + 2 + ai
    axe_key = axe_name[:5]
    count = axe_counts[axe_key]
    ws.cell(row=r, column=1, value=axe_name)
    ws.cell(row=r, column=2, value=count)
    for ci in range(1, 7):
        ws.cell(row=r, column=ci).font = FONT_BODY; ws.cell(row=r, column=ci).alignment = ALIGN_LEFT if ci == 1 else ALIGN_CENTER
        ws.cell(row=r, column=ci).border = THIN_BORDER
        ws.cell(row=r, column=ci).fill = FILL_LIGHT_GRAY if ai % 2 == 1 else FILL_WHITE
    ai += 1

# Section D: Avancement par domaine ACBF
sec_d_row = sec_c_row + 2 + ai + 2
ws.cell(row=sec_d_row, column=1, value="D. AVANCEMENT PAR DOMAINE ACBF").font = Font(name="Calibri", size=12, bold=True, color=DARK_BLUE)
acbf_headers_d = ["Domaine ACBF", "Nombre de livrables", "Statut principal"]
for ci, h in enumerate(acbf_headers_d, 1):
    ws.cell(row=sec_d_row+1, column=ci, value=h)
apply_header(ws, sec_d_row+1, 3)

for di_idx, (domain_id, domain_name, livrables) in enumerate(ACBF_DATA):
    r = sec_d_row + 2 + di_idx
    ws.cell(row=r, column=1, value=f"{domain_id}. {domain_name}")
    ws.cell(row=r, column=2, value=len(livrables))
    statuses = [l[6] for l in livrables]
    main_status = "Disponible" if statuses.count("Disponible") > len(livrables)/2 else "En cours"
    ws.cell(row=r, column=3, value=main_status)
    for ci in range(1, 4):
        ws.cell(row=r, column=ci).font = FONT_BODY; ws.cell(row=r, column=ci).alignment = ALIGN_LEFT if ci == 1 else ALIGN_CENTER
        ws.cell(row=r, column=ci).border = THIN_BORDER
        ws.cell(row=r, column=ci).fill = FILL_LIGHT_GRAY if di_idx % 2 == 1 else FILL_WHITE

set_widths(ws, {1:45, 2:25, 3:18, 4:15, 5:15, 6:15, 7:20})

# ============================================================
# FINAL: Save workbook
# ============================================================
# Remove default empty sheet if it's still the first one and was renamed
output_path = os.path.join(os.path.dirname(__file__), 'PTA_Maitre_AAEA_2026_FINAL.xlsx')
wb.properties.creator = "Z.ai"
wb.properties.title = "PTA Maître AAEA 2026"
wb.properties.subject = "Plan de Travail Annuel — Association Africaine de l'Eau et de l'Assainissement"
wb.save(output_path)

print(f"\n{'='*60}")
print(f"FICHIER GÉNÉRÉ AVEC SUCCÈS")
print(f"{'='*60}")
print(f"Fichier: {output_path}")
print(f"Nombre de feuilles: {len(wb.sheetnames)}")
print(f"Feuilles: {', '.join(wb.sheetnames[:7])}...")
print(f"Membres AAEA: {len(TEAM)}")
print(f"Total activités PTA: {total_acts}")
print(f"Livrables ACBF: {total_acbf_livrables}")
print(f"Entrées RACI: {len(RACI_DATA)}")
