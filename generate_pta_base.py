#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PTA Maître AAEA 2026 — Part 1: Base styles, reference sheets, RACI
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import datetime

# ============================================================
# CONSTANTS & STYLES
# ============================================================
DARK_BLUE = "1F3864"
MED_BLUE = "2E75B6"
LIGHT_BLUE = "D6E4F0"
LIGHT_GRAY = "F2F2F2"
WHITE = "FFFFFF"
GREEN_BG = "C6EFCE"
BLUE_BG = "BDD7EE"
RED_BG = "FFC7CE"
ORANGE_BG = "FCE4D6"
GRAY_BG = "D9D9D9"
VIOLET_BG = "D0CECE"
GOLD_BG = "FFF2CC"

FONT_HEADER = Font(name="Calibri", size=10, bold=True, color=WHITE)
FONT_TITLE = Font(name="Calibri", size=14, bold=True, color=DARK_BLUE)
FONT_SUBTITLE = Font(name="Calibri", size=11, bold=True, color=MED_BLUE)
FONT_BODY = Font(name="Calibri", size=10, color="333333")
FONT_BODY_BOLD = Font(name="Calibri", size=10, bold=True, color="333333")
FONT_GREEN = Font(name="Calibri", size=10, color="006100")
FONT_RED = Font(name="Calibri", size=10, color="9C0006")
FONT_ORANGE = Font(name="Calibri", size=10, color="9C6500")

FILL_HEADER = PatternFill(start_color=DARK_BLUE, end_color=DARK_BLUE, fill_type="solid")
FILL_SUBHEADER = PatternFill(start_color=MED_BLUE, end_color=MED_BLUE, fill_type="solid")
FILL_LIGHT_BLUE = PatternFill(start_color=LIGHT_BLUE, end_color=LIGHT_BLUE, fill_type="solid")
FILL_LIGHT_GRAY = PatternFill(start_color=LIGHT_GRAY, end_color=LIGHT_GRAY, fill_type="solid")
FILL_WHITE = PatternFill(start_color=WHITE, end_color=WHITE, fill_type="solid")
FILL_GREEN = PatternFill(start_color=GREEN_BG, end_color=GREEN_BG, fill_type="solid")
FILL_BLUE = PatternFill(start_color=BLUE_BG, end_color=BLUE_BG, fill_type="solid")
FILL_RED = PatternFill(start_color=RED_BG, end_color=RED_BG, fill_type="solid")
FILL_ORANGE = PatternFill(start_color=ORANGE_BG, end_color=ORANGE_BG, fill_type="solid")
FILL_GRAY = PatternFill(start_color=GRAY_BG, end_color=GRAY_BG, fill_type="solid")
FILL_VIOLET = PatternFill(start_color=VIOLET_BG, end_color=VIOLET_BG, fill_type="solid")
FILL_GOLD = PatternFill(start_color=GOLD_BG, end_color=GOLD_BG, fill_type="solid")
FILL_GANTT = PatternFill(start_color=MED_BLUE, end_color=MED_BLUE, fill_type="solid")

THIN_BORDER = Border(
    left=Side(style="thin", color="B4C6E7"),
    right=Side(style="thin", color="B4C6E7"),
    top=Side(style="thin", color="B4C6E7"),
    bottom=Side(style="thin", color="B4C6E7"),
)

ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_LEFT_TOP = Alignment(horizontal="left", vertical="top", wrap_text=True)
ALIGN_TITLE = Alignment(horizontal="left", vertical="center")

STATUS_FILLS = {
    "Non démarré": FILL_GRAY, "En cours": FILL_BLUE, "Réalisé": FILL_GREEN,
    "En retard": FILL_RED, "Suspendu": FILL_VIOLET, "À reprogrammer": FILL_ORANGE,
}
STATUS_FONTS = {
    "Non démarré": FONT_BODY, "En cours": Font(name="Calibri", size=10, color="1F4E79"),
    "Réalisé": FONT_GREEN, "En retard": FONT_RED,
    "Suspendu": Font(name="Calibri", size=10, color="595959"),
    "À reprogrammer": FONT_ORANGE,
}

MONTHS = ["Avril 2026","Mai 2026","Juin 2026","Juillet 2026","Août 2026","Septembre 2026","Octobre 2026","Novembre 2026","Décembre 2026"]
MONTH_DATES = [(2026,4),(2026,5),(2026,6),(2026,7),(2026,8),(2026,9),(2026,10),(2026,11),(2026,12)]

def apply_header(ws, row, max_col, fill=FILL_HEADER, font=FONT_HEADER):
    for c in range(1, max_col+1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill; cell.font = font; cell.alignment = ALIGN_CENTER; cell.border = THIN_BORDER

def apply_data_row(ws, row, max_col, alt=False):
    fill = FILL_LIGHT_GRAY if alt else FILL_WHITE
    for c in range(1, max_col+1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill; cell.font = FONT_BODY; cell.alignment = ALIGN_LEFT; cell.border = THIN_BORDER

def set_widths(ws, widths):
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w

def write_title(ws, row, col, text, merge_end=None):
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = FONT_TITLE; cell.alignment = ALIGN_TITLE
    if merge_end: ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=merge_end)

# ============================================================
# ACBF DOMAIN DATA
# ============================================================
ACBF_DATA = [
    (1,"Governance & Organizational Structure",[
        ("1.1","Constitutive documents","Documents constitutifs de l'AAEA","Cabinet DEx","CONF","Haute","Disponible"),
        ("1.2","Governance manual or Board Charter","Manuel de gouvernance ou Charte du CA","Cabinet DEx","CONF","Haute","Disponible"),
        ("1.3","List of Board members with roles and terms of office","Liste des membres du CA avec rôles et mandats","Cabinet DEx","CONF","Haute","Disponible"),
        ("1.4","Board meeting minutes for the last two years","PV des réunions du CA (2 dernières années)","Cabinet DEx","ADX","Haute","Disponible"),
        ("1.5","Organizational structure chart","Organigramme institutionnel","Cabinet DEx","CONF","Haute","Disponible"),
        ("1.6","Organizational policies","Politiques institutionnelles (délégation, éthique, conflit d'intérêts)","Cabinet DEx","CONF","Haute","À compléter")]),
    (2,"Strategic & Operational Planning",[
        ("2.1","Current Strategic Plan","Plan stratégique AAEA 2026-2030","Cabinet DEx","DEX","Haute","Disponible"),
        ("2.2","Annual Work Plans (last 2-3 years)","PTA annuels (2-3 dernières années)","Toutes","CONF","Haute","En cours"),
        ("2.3","Annual performance reports","Rapports annuels de performance","Toutes","CONF","Haute","À produire"),
        ("2.4","Theory of Change / Results Framework","Théorie du changement et cadre de résultats","Cabinet DEx","MEAL","Moyenne","En cours"),
        ("2.5","Partnership strategy or collaboration framework","Stratégie de partenariat","DSMP","DSMP","Moyenne","À produire")]),
    (3,"Program & Project Management",[
        ("3.1","List of ongoing and completed programs/projects","Liste programmes et projets en cours/terminés","DSMP","DSMP","Haute","À actualiser"),
        ("3.2","Project proposals submitted","Propositions de projets soumises","DSMP","DSMP","Haute","À produire"),
        ("3.3","Project performance reports","Rapports de performance des projets","DSMP","MEAL","Haute","En cours"),
        ("3.4","Monitoring tools, dashboards, project templates","Outils de suivi, tableaux de bord, modèles","Cabinet DEx","MEAL","Haute","En cours"),
        ("3.5","Program implementation guidelines or SOPs","Guide d'implémentation / SOPs","DSMP","CONF","Moyenne","À produire")]),
    (4,"Monitoring, Evaluation, Accountability & Learning — MEAL",[
        ("4.1","MEAL policy or framework","Politique ou cadre MEAL","Cabinet DEx","MEAL","Haute","En cours"),
        ("4.2","MEAL plans for key projects","Plans MEAL des projets clés","DSMP","MEAL","Haute","À produire"),
        ("4.3","Evaluation reports","Rapports d'évaluation","DSMP","MEAL","Moyenne","À produire"),
        ("4.4","Learning agenda or knowledge management guidelines","Agenda d'apprentissage et guidelines KM","Cabinet DEx","KNOW","Moyenne","À produire"),
        ("4.5","Data quality assurance procedures","Procédures d'assurance qualité des données","Cabinet DEx","MEAL","Haute","En cours")]),
    (5,"Human Resources & Leadership",[
        ("5.1","HR policy manual","Manuel de politiques RH","DAF","RH","Haute","Disponible"),
        ("5.2","Staff list with roles, qualifications and tenure","Liste du staff avec rôles, qualifications, ancienneté","DAF","RH","Haute","Disponible"),
        ("5.3","Job descriptions for key roles","Fiches de poste des postes clés","DAF","RH","Haute","Disponible"),
        ("5.4","Performance appraisal tools and summaries","Outils et synthèses d'évaluation du personnel","DAF","RH","Moyenne","Disponible"),
        ("5.5","Training and capacity-building records","Registre des formations","DAF","ARH","Moyenne","À mettre à jour"),
        ("5.6","Organizational culture surveys","Enquêtes de culture organisationnelle","DAF","RH","Basse","Non disponible")]),
    (6,"Financial Management & Compliance",[
        ("6.1","Audited financial statements (last 3 years)","États financiers audités (3 dernières années)","DAF","FIN","Haute","Disponible"),
        ("6.2","Current year budget and previous 2 years' budgets","Budgets annuels","DAF","FIN","Haute","Disponible"),
        ("6.3","Financial management policy and procedures manual","Manuel de politiques et procédures financières","DAF","FIN","Haute","Disponible"),
        ("6.4","Procurement policy and procedures","Politique et procédures d'achat","DAF","LOG","Haute","Disponible"),
        ("6.5","Internal audit reports","Rapports d'audit interne","DAF","FIN","Moyenne","Non disponible"),
        ("6.6","Compliance certificates","Certificats de conformité","DAF","FIN","Haute","Disponible")]),
    (7,"Administrative & Operational Systems",[
        ("7.1","Operations manual or administration procedures","Manuel d'opérations ou procédures administratives","DAF","DAF","Haute","Disponible"),
        ("7.2","Procurement records","Registres des achats","DAF","LOG","Moyenne","Disponible"),
        ("7.3","Asset register","Registre des immobilisations","DAF","LOG","Haute","À mettre à jour"),
        ("7.4","Logistics and fleet management guidelines","Guide gestion logistique et parc automobile","DAF","LOG","Moyenne","À produire"),
        ("7.5","Risk management policy or risk register","Politique de gestion des risques","Cabinet DEx","CONF","Haute","À produire")]),
    (8,"ICT, Digital Systems & Infrastructure",[
        ("8.1","ICT policy","Politique TIC","Cabinet DEx","NUM","Haute","Disponible"),
        ("8.2","List of digital systems used","Liste des systèmes numériques utilisés","Cabinet DEx","NUM","Haute","Disponible"),
        ("8.3","Cybersecurity guidelines","Directives de cybersécurité","Cabinet DEx","NUM","Haute","Disponible"),
        ("8.4","ICT infrastructure inventory","Inventaire de l'infrastructure TIC","Cabinet DEx","NUM","Moyenne","Disponible"),
        ("8.5","Website analytics and digital engagement reports","Analytiques web et engagement numérique","Cabinet DEx","NUM","Moyenne","En cours")]),
    (9,"Communications, Advocacy & Visibility",[
        ("9.1","Communication strategy","Stratégie de communication","Cabinet DEx","COM","Haute","Disponible"),
        ("9.2","Advocacy strategy or messaging frameworks","Stratégie de plaidoyer","Cabinet DEx","COM","Haute","Disponible"),
        ("9.3","Branding guidelines","Guide de marque et identité visuelle","Cabinet DEx","COM","Moyenne","Disponible"),
        ("9.4","Samples of newsletters, publications, media engagement","Échantillons newsletters et publications","Cabinet DEx","COM","Moyenne","Disponible"),
        ("9.5","Social media analytics or reports","Analytiques des réseaux sociaux","Cabinet DEx","COM","Moyenne","En cours")]),
    (10,"Membership & Stakeholder Management",[
        ("10.1","Membership policy and criteria","Politique et critères d'adhésion","DSMP","MEMB","Haute","Disponible"),
        ("10.2","Updated membership list","Liste des membres mise à jour","DSMP","MEMB","Haute","Disponible"),
        ("10.3","Membership benefits package or guidelines","Guide des avantages membres","DSMP","MEMB","Haute","Disponible"),
        ("10.4","Records of member engagement","Registres d'engagement des membres","DSMP","MEMB","Moyenne","À actualiser"),
        ("10.5","Stakeholder engagement map","Cartographie des parties prenantes","DSMP","DSMP","Moyenne","À produire")]),
    (11,"Sustainability, Resource Mobilization & Partnerships",[
        ("11.1","Resource mobilization strategy","Stratégie de mobilisation des ressources","DSMP","DSMP","Haute","Disponible"),
        ("11.2","Donor mapping or engagement plan","Cartographie des bailleurs","DSMP","DSMP","Moyenne","À produire"),
        ("11.3","Grant proposals and fundraising materials","Propositions de subvention et collecte de fonds","DSMP","DSMP","Haute","À produire"),
        ("11.4","Records of past and current donor engagements","Registres des engagements bailleurs","DSMP","DSMP","Moyenne","À actualiser"),
        ("11.5","Financial sustainability plan","Plan de durabilité financière","Cabinet DEx","DEX","Haute","À produire")]),
    (12,"Legal & Compliance",[
        ("12.1","Proof of legal registration","Preuve d'enregistrement légal","DAF","DAF","Haute","Disponible"),
        ("12.2","Annual statutory filings","Déclarations statutaires annuelles","DAF","FIN","Moyenne","Disponible"),
        ("12.3","Insurance certificates","Certificats d'assurance","DAF","FIN","Basse","Non disponible"),
        ("12.4","Partnership agreements / MoUs","Accords de partenariat / MoUs","Cabinet DEx","DEX","Haute","À actualiser"),
        ("12.5","Licenses and regulatory compliance documents","Licences et conformité réglementaire","DAF","DAF","Haute","Disponible")]),
    (13,"Research and Knowledge Management",[
        ("13.1","Project Document Knowledge Management","Document de projet gestion des connaissances","DSMP","KNOW","Moyenne","Disponible"),
        ("13.2","Strategy Document Knowledge Management","Document de stratégie gestion des connaissances","DSMP","KNOW","Moyenne","Disponible"),
        ("13.3","Research programs, strategy and templates","Programmes de recherche et modèles","DSMP","KNOW","Moyenne","À produire"),
        ("13.4","FIUWA-related documents","Documents liés au FIUWA","DSMP","KNOW","Basse","Disponible")]),
    (14,"Optional / Supporting Documents",[
        ("14.1","Staff or member satisfaction surveys","Enquêtes de satisfaction","Toutes","MEAL","Basse","À produire"),
        ("14.2","Organizational risk assessments","Évaluations des risques organisationnels","Cabinet DEx","CONF","Moyenne","À produire"),
        ("14.3","Gender and inclusion policy","Politique genre et inclusion","DSMP","GEN","Moyenne","Disponible"),
        ("14.4","Organizational security policy","Politique de sécurité organisationnelle","DAF","DAF","Basse","À produire"),
        ("14.5","Benchmarking reports or accreditation documents","Rapports de benchmarking","Cabinet DEx","CONF","Basse","À produire")]),
]

STRATEGIC_AXES = [
    ("AXE 1","Renforcement des capacités","Renforcer durablement les compétences techniques, managériales, institutionnelles et de plaidoyer des acteurs WASH en Afrique","Professionnalisation des RH WASH; Formation et certification; Amélioration des performances des services; Renforcement des capacités internes de l'AAEA","Nombre de professionnels formés et certifiés; Taux de satisfaction des bénéficiaires; Nombre de partenariats WOPs; Nombre de formations dispensées","DSMP; Cabinet DEx"),
    ("AXE 2","Développement des services aux membres","Structurer et déployer une offre de services intégrée, différenciée et à forte valeur ajoutée pour les membres et partenaires WASH","Augmentation du recours aux services AAEA; Amélioration de la satisfaction membres; Renforcement des performances des opérateurs","Taux d'utilisation des services; Nombre d'institutions accompagnées; Niveau de satisfaction; Évolution des performances via benchmarking","DSMP; Cabinet DEx"),
    ("AXE 3","Développement des partenariats","Consolider, structurer et élargir les partenariats institutionnels, techniques et financiers de l'AAEA","Portefeuille de partenariats diversifié; Augmentation des ressources mobilisées; Projets multi-pays coordonnés","Nombre de partenariats formalisés; Volumes de financements mobilisés; Nombre de projets multi-pays; Niveau d'alignement","DSMP; Cabinet DEx"),
    ("AXE 4","Gouvernance et durabilité institutionnelle","Consolider une gouvernance moderne, transparente et responsable, et assurer la durabilité financière et opérationnelle de l'AAEA","Gouvernance alignée sur les standards internationaux; Autonomie financière accrue; Pilotage stratégique renforcé","Part des ressources propres; Taux de mise en œuvre du Plan stratégique; Régularité des audits; Niveau de conformité","Cabinet DEx; DAF"),
    ("AXE 5","Données, innovation et transformation digitale","Faire de la donnée, de l'innovation et du numérique des leviers structurants de transformation du secteur WASH","Amélioration de la disponibilité et qualité des données WASH; Prise de décision fondée sur les données; Plateforme continentale de référence","Nombre d'outils numériques opérationnels; Qualité des rapports de performance; Nombre de contributeurs à l'observatoire WASH","Cabinet DEx; DSMP"),
]

TEAM = [
    {"no":1,"code":"DEX","name":"François Olivier Gosso","poste":"Directeur Exécutif","direction":"Cabinet Direction Exécutive","superior":"Conseil de Direction","block":"A","activities":"Définition et mise en œuvre de la politique stratégique; Mise en œuvre des décisions des instances; Relations institutionnelles; Coordination de la DEx; Veille règlementaire","acbf":"1,2,3,4,9,11","axes":"AXE 1, AXE 2, AXE 3, AXE 4, AXE 5","sheet":"PTA_01_Directeur_Executif"},
    {"no":2,"code":"DSMP","name":"Moussa Seck","poste":"Directeur Services aux Membres et des Programmes","direction":"Direction des Services aux Membres et des Programmes","superior":"Directeur Exécutif","block":"B","activities":"Services aux membres; Programmes; Partenariats; Interface CST; Événements; Mobilisation des ressources; Veille règlementaire","acbf":"2,3,4,10,11,13","axes":"AXE 1, AXE 2, AXE 3, AXE 5","sheet":"PTA_02_DSMP"},
    {"no":3,"code":"DAF","name":"Olivier Gnanpa","poste":"Directeur Administration et Finance","direction":"Direction Administrative et Financière","superior":"Directeur Exécutif","block":"C","activities":"Gestion RH; Comptabilité; Trésorerie; Budgets; Appui programmes et projets; Logistique et achats; Veille règlementaire","acbf":"5,6,7,8,12","axes":"AXE 4, AXE 5","sheet":"PTA_03_DAF"},
    {"no":4,"code":"CONF","name":"Christian ZOCLI","poste":"Responsable Conformité & Performance","direction":"Cabinet Direction Exécutive","superior":"Directeur Exécutif","block":"A","activities":"Coordination Système Management Qualité; Appui projets; Développement Durable; Reporting institutionnel","acbf":"1,2,4,7,14","axes":"AXE 4, AXE 5","sheet":"PTA_04_Conformite_Performance"},
    {"no":5,"code":"MEAL","name":"Alexandre KANGA","poste":"Responsable Données et Suivi-évaluation","direction":"Cabinet Direction Exécutive","superior":"Directeur Exécutif","block":"A","activities":"Gestion des données; Suivi-évaluation; Redevabilité et apprentissage; Appui projets","acbf":"4,5,8,13","axes":"AXE 4, AXE 5","sheet":"PTA_05_Donnees_MEAL"},
    {"no":6,"code":"NUM","name":"Nicaise KOUAKOU","poste":"Responsable Développement Numérique et Innovation","direction":"Cabinet Direction Exécutive","superior":"Directeur Exécutif","block":"A","activities":"Gestion des actifs TIC; Développement applicatifs; Cybersécurité","acbf":"8,5,4","axes":"AXE 5, AXE 4","sheet":"PTA_06_Numerique_Innovation"},
    {"no":7,"code":"COM","name":"Stephanie Nzickonan","poste":"Responsable Communication","direction":"Cabinet Direction Exécutive","superior":"Directeur Exécutif","block":"A","activities":"Communication institutionnelle; Interface journalistes; Communication événementielle","acbf":"9,4,13","axes":"AXE 2, AXE 4, AXE 5","sheet":"PTA_07_Communication"},
    {"no":8,"code":"ADX","name":"Mariam Ba Coulibaly","poste":"Assistante du Directeur Exécutif","direction":"Cabinet Direction Exécutive","superior":"Directeur Exécutif","block":"A","activities":"Assistance gestion DEx; Interface parties prenantes; Gestion administrative (courriers, CR AG…)","acbf":"7,1,2","axes":"AXE 4","sheet":"PTA_08_Assistante_DEx"},
    {"no":9,"code":"ASS","name":"Valentin Yao","poste":"Coordonnateur Senior Assainissement","direction":"Direction des Services aux Membres et des Programmes","superior":"DSMP","block":"B","activities":"Programmes assainissement; Appui CST; Partenariat Assainissement","acbf":"3,4,13","axes":"AXE 1, AXE 2, AXE 3","sheet":"PTA_09_Coord_Assainissement"},
    {"no":10,"code":"EAU","name":"Dr Hemez Kouassi","poste":"Coordonnateur Eau","direction":"Direction des Services aux Membres et des Programmes","superior":"DSMP","block":"B","activities":"Programmes Eau; Appui CST; Partenariat Eau","acbf":"3,4,13","axes":"AXE 1, AXE 2, AXE 3","sheet":"PTA_10_Coord_Eau"},
    {"no":11,"code":"GEN","name":"Dr Leticia Ackun","poste":"Coordonnatrice Senior Genre et Réseaux","direction":"Direction des Services aux Membres et des Programmes","superior":"DSMP","block":"B","activities":"Programme genre; Partenariat réseaux; Réseaux professionnels WASH","acbf":"3,10,14,13","axes":"AXE 1, AXE 2, AXE 3","sheet":"PTA_11_Genre_Reseaux"},
    {"no":12,"code":"KNOW","name":"Djalia Umutangampundu","poste":"Responsable projets, gestion et partage de connaissances","direction":"Direction des Services aux Membres et des Programmes","superior":"DSMP","block":"B","activities":"Développement et suivi projets; Gestion et partage connaissances; Réseaux jeunes; Relations Académies","acbf":"3,13,4,10","axes":"AXE 1, AXE 2, AXE 5","sheet":"PTA_12_Projets_Connaissances"},
    {"no":13,"code":"MEMB","name":"Micheline Lawson","poste":"Responsable événements et services aux membres","direction":"Direction des Services aux Membres et des Programmes","superior":"DSMP","block":"B","activities":"Réseau des membres; Engagement membres; Services à valeur ajoutée; Organisation événements","acbf":"10,3,9","axes":"AXE 2, AXE 3","sheet":"PTA_13_Evenements_Membres"},
    {"no":14,"code":"SPON","name":"Kalou Aimé Digbeu","poste":"Responsable Expositions et sponsoring","direction":"Direction des Services aux Membres et des Programmes","superior":"DSMP","block":"B","activities":"Développement sponsoring; Appui organisation JPO et expositions","acbf":"11,3,9","axes":"AXE 3, AXE 2","sheet":"PTA_14_Expositions_Sponsoring"},
    {"no":15,"code":"PROJASS","name":"Julian Musime","poste":"Chargé de projets assainissement","direction":"Direction des Services aux Membres et des Programmes","superior":"Coordonnateur Senior Assainissement","block":"B","activities":"Gestion projets assainissement; Appui président CST; Activités régions SUD-EST","acbf":"3,4,10","axes":"AXE 1, AXE 2","sheet":"PTA_15_Charge_Projets_Assainissement"},
    {"no":16,"code":"ASM","name":"Khady Dankoulou","poste":"Assistante DSMP Services aux Membres","direction":"Direction des Services aux Membres et des Programmes","superior":"DSMP","block":"B","activities":"Assistance services aux membres; Appui recouvrement cotisations et AGR","acbf":"10,6","axes":"AXE 2, AXE 4","sheet":"PTA_16_Assistante_DSMP_Membres"},
    {"no":17,"code":"ASPP","name":"Benedicte Kanga","poste":"Assistante DSMP Programmes, Projets et Partenariats","direction":"Direction des Services aux Membres et des Programmes","superior":"DSMP","block":"B","activities":"Assistance programmes/projets/partenariats; Appui suivi-évaluation; Appui recouvrement","acbf":"3,4,10","axes":"AXE 2, AXE 4","sheet":"PTA_17_Assistante_DSMP_Programmes"},
    {"no":18,"code":"RH","name":"Emmanuel Kouadio","poste":"Responsable des ressources humaines","direction":"Direction Administrative et Financière","superior":"DAF","block":"C","activities":"Recrutements; Développement compétences; Gestion administrative et sociale","acbf":"5,7","axes":"AXE 4","sheet":"PTA_18_RH"},
    {"no":19,"code":"ARH","name":"Corine Assienin","poste":"Assistante Ressources Humaines","direction":"Direction Administrative et Financière","superior":"Responsable RH","block":"C","activities":"Appui RH; Gestion chauffeurs; Requêtes administratives staff","acbf":"5,7","axes":"AXE 4","sheet":"PTA_19_Assistante_RH"},
    {"no":20,"code":"FIN","name":"Sonia Nguessan","poste":"Responsable comptable et finance","direction":"Direction Administrative et Financière","superior":"DAF","block":"C","activities":"Comptabilité; Suivi trésorerie; Facturation; Appui audits financiers","acbf":"6,7,12","axes":"AXE 4","sheet":"PTA_20_Comptable_Finance"},
    {"no":21,"code":"TRES","name":"Vanessa Tihi","poste":"Comptable Senior en charge de la Trésorerie","direction":"Direction Administrative et Financière","superior":"Responsable comptable et finance","block":"C","activities":"Gestion paiements; Suivi comptes bancaires; Appui audits","acbf":"6,7","axes":"AXE 4","sheet":"PTA_21_Tresorerie"},
    {"no":22,"code":"ACF","name":"Franc Mabio","poste":"Assistant comptable","direction":"Direction Administrative et Financière","superior":"Responsable comptable et finance","block":"C","activities":"Facturation; Comptabilité fournisseurs et clients","acbf":"6,7","axes":"AXE 4","sheet":"PTA_22_Assistant_Comptable"},
    {"no":23,"code":"ATRES","name":"Edwidge Gueu","poste":"Assistante comptable volet trésorerie","direction":"Direction Administrative et Financière","superior":"Comptable Senior Trésorerie","block":"C","activities":"Appui paiements; Appui suivi comptes bancaires","acbf":"6,7","axes":"AXE 4","sheet":"PTA_23_Assistante_Tresorerie"},
    {"no":24,"code":"AGR","name":"Théodora Kouakou","poste":"Assistante comptable services aux membres et AGR","direction":"Direction Administrative et Financière","superior":"Responsable comptable et finance","block":"C","activities":"Appui facturation; Appui recouvrement cotisations et AGR","acbf":"6,10","axes":"AXE 2, AXE 4","sheet":"PTA_24_Comptable_Membres_AGR"},
    {"no":25,"code":"LOG","name":"Amos Yao","poste":"Responsable Logistique et Achats","direction":"Direction Administrative et Financière","superior":"DAF","block":"C","activities":"Gestion patrimoine; Achats; Relations fournisseurs","acbf":"7,6","axes":"AXE 4","sheet":"PTA_25_Logistique_Achats"},
    {"no":26,"code":"CLOG","name":"Abdoulaye Fadiga","poste":"Chargé Logistique et Achats","direction":"Direction Administrative et Financière","superior":"Responsable Logistique et Achats","block":"C","activities":"Appui patrimoine; Appui achats; Gestion parc automobile","acbf":"7","axes":"AXE 4","sheet":"PTA_26_Charge_Logistique_Achats"},
    {"no":27,"code":"CHAUF1","name":"Mathieu Kouakou","poste":"Chauffeur","direction":"Direction Administrative et Financière","superior":"Responsable Logistique et Achats","block":"C","activities":"Courses; Appui gestion parc automobile","acbf":"7","axes":"","sheet":"PTA_27_Chauffeur_1"},
    {"no":28,"code":"CHAUF2","name":"Dominique Diézahi","poste":"Chauffeur","direction":"Direction Administrative et Financière","superior":"Responsable Logistique et Achats","block":"C","activities":"Courses; Appui gestion parc automobile","acbf":"7","axes":"","sheet":"PTA_28_Chauffeur_2"},
]

SHEET_NAMES = [
    "Référentiel ACBF","Référentiel axes stratégiques","Référentiel équipe AAEA",
    "Matrice RACI institutionnelle","PTA consolidé AAEA","Gantt consolidé AAEA",
    "Tableau de bord de suivi",
    "PTA_01_Directeur_Executif","PTA_02_DSMP","PTA_03_DAF",
    "PTA_04_Conformite_Performance","PTA_05_Donnees_MEAL","PTA_06_Numerique_Innovation",
    "PTA_07_Communication","PTA_08_Assistante_DEx","PTA_09_Coord_Assainissement",
    "PTA_10_Coord_Eau","PTA_11_Genre_Reseaux","PTA_12_Projets_Connaissances",
    "PTA_13_Evenements_Membres","PTA_14_Expositions_Sponsoring",
    "PTA_15_Charge_Projets_Assainissement","PTA_16_Assistante_DSMP_Membres",
    "PTA_17_Assistante_DSMP_Programmes","PTA_18_RH","PTA_19_Assistante_RH",
    "PTA_20_Comptable_Finance","PTA_21_Tresorerie","PTA_22_Assistant_Comptable",
    "PTA_23_Assistante_Tresorerie","PTA_24_Comptable_Membres_AGR",
    "PTA_25_Logistique_Achats","PTA_26_Charge_Logistique_Achats",
    "PTA_27_Chauffeur_1","PTA_28_Chauffeur_2",
]

PTA_COLS = ["N°","Code PTA","Axe stratégique principal","Axe(s) secondaire(s)","Domaine ACBF","Livrable ACBF associé","Objectif annuel","Activité PTA","Tâches détaillées","Livrable attendu","Responsable principal","Contributeur(s)","Validateur","Date début","Date fin","Durée estimée","Priorité","Indicateur de performance","Source de vérification","Statut","Taux d'avancement","Risque / contrainte","Commentaires"]
CONSOL_COLS = ["N°","Code PTA","Nom du responsable","Poste","Direction / unité","Axe stratégique principal","Axe(s) secondaire(s)","Domaine ACBF","Livrable ACBF associé","Objectif annuel","Activité PTA","Tâches détaillées","Livrable attendu","Contributeur(s)","Validateur","Date début","Date fin","Durée estimée","Priorité","Indicateur de performance","Source de vérification","Statut","Taux d'avancement","Risque / contrainte","Commentaires"]
GANTT_COLS = ["N°","Code PTA","Responsable","Activité PTA","Date début","Date fin","Durée","Statut","Priorité"] + MONTHS

print("Part 1: Styles and data structures loaded successfully.")
print(f"Team: {len(TEAM)}, ACBF Domains: {len(ACBF_DATA)}, Strategic Axes: {len(STRATEGIC_AXES)}")
