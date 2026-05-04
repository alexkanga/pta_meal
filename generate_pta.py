#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PTA Maître AAEA 2026 — Générateur du fichier Excel final
Fichier : PTA_Maitre_AAEA_2026_FINAL.xlsx
35+ feuilles, 28 PTA individuels, consolidés, Gantt, RACI, Tableau de bord
"""

import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from copy import copy
import datetime

wb = openpyxl.Workbook()

# ============================================================
# CONSTANTS & STYLE DEFINITIONS
# ============================================================

# Colors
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

# Fonts
FONT_HEADER = Font(name="Calibri", size=10, bold=True, color=WHITE)
FONT_HEADER_DARK = Font(name="Calibri", size=10, bold=True, color=DARK_BLUE)
FONT_TITLE = Font(name="Calibri", size=14, bold=True, color=DARK_BLUE)
FONT_SUBTITLE = Font(name="Calibri", size=11, bold=True, color=MED_BLUE)
FONT_BODY = Font(name="Calibri", size=10, color="333333")
FONT_BODY_BOLD = Font(name="Calibri", size=10, bold=True, color="333333")
FONT_ID = Font(name="Calibri", size=10, color=MED_BLUE)
FONT_GREEN = Font(name="Calibri", size=10, color="006100")
FONT_RED = Font(name="Calibri", size=10, color="9C0006")
FONT_ORANGE = Font(name="Calibri", size=10, color="9C6500")

# Fills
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

# Borders
THIN_BORDER = Border(
    left=Side(style="thin", color="B4C6E7"),
    right=Side(style="thin", color="B4C6E7"),
    top=Side(style="thin", color="B4C6E7"),
    bottom=Side(style="thin", color="B4C6E7"),
)
BOTTOM_BORDER = Border(bottom=Side(style="thin", color=DARK_BLUE))

# Alignments
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_LEFT_TOP = Alignment(horizontal="left", vertical="top", wrap_text=True)
ALIGN_TITLE = Alignment(horizontal="left", vertical="center")

# Months for Gantt
MONTHS = [
    ("Avril 2026", 4, 2026),
    ("Mai 2026", 5, 2026),
    ("Juin 2026", 6, 2026),
    ("Juillet 2026", 7, 2026),
    ("Août 2026", 8, 2026),
    ("Septembre 2026", 9, 2026),
    ("Octobre 2026", 10, 2026),
    ("Novembre 2026", 11, 2026),
    ("Décembre 2026", 12, 2026),
]

# Status fills mapping
STATUS_FILLS = {
    "Non démarré": FILL_GRAY,
    "En cours": FILL_BLUE,
    "Réalisé": FILL_GREEN,
    "En retard": FILL_RED,
    "Suspendu": FILL_VIOLET,
    "À reprogrammer": FILL_ORANGE,
}

STATUS_FONTS = {
    "Non démarré": FONT_BODY,
    "En cours": Font(name="Calibri", size=10, color="1F4E79"),
    "Réalisé": FONT_GREEN,
    "En retard": FONT_RED,
    "Suspendu": Font(name="Calibri", size=10, color="595959"),
    "À reprogrammer": FONT_ORANGE,
}


# ============================================================
# TEAM DATA
# ============================================================

TEAM = [
    {"no": 1, "code": "DEX", "name": "François Olivier Gosso", "poste": "Directeur Exécutif",
     "direction": "Cabinet Direction Exécutive", "superior": "Conseil de Direction",
     "attachment": "", "block": "A",
     "activities": "Définition et mise en œuvre de la politique stratégique; Mise en œuvre des décisions des instances (AG, CD, CST); Relation avec les organisations et les institutions; Coordination des activités de la Direction Exécutive; Veille règlementaire, normative et légale",
     "acbf": "1,2,3,4,9,11", "axes": "AXE 1, AXE 2, AXE 3, AXE 4, AXE 5",
     "sheet": "PTA_01_Directeur_Executif"},
    {"no": 2, "code": "DSMP", "name": "Moussa Seck", "poste": "Directeur Services aux Membres et des Programmes",
     "direction": "Direction des Services aux Membres et des Programmes", "superior": "Directeur Exécutif",
     "attachment": "", "block": "B",
     "activities": "Services aux membres; Programmes; Partenariats; Interface CST; SC Engagement adhésion; SC Renforcement Capacité Comité programmes; Événements; Mobilisation des ressources financières; Veille règlementaire, normative et légale",
     "acbf": "2,3,4,10,11,13", "axes": "AXE 1, AXE 2, AXE 3, AXE 5",
     "sheet": "PTA_02_DSMP"},
    {"no": 3, "code": "DAF", "name": "Olivier Gnanpa", "poste": "Directeur Administration et Finance",
     "direction": "Direction Administrative et Financière", "superior": "Directeur Exécutif",
     "attachment": "", "block": "C",
     "activities": "Développement et gestion des ressources humaines; Gestion de la comptabilité; Gestion de la trésorerie; Élaboration et suivi des budgets; Appui au développement et mise en œuvre des programmes et projets; Gestion de la logistique et des achats; Veille règlementaire, normative et légale",
     "acbf": "5,6,7,8,12", "axes": "AXE 4, AXE 5",
     "sheet": "PTA_03_DAF"},
    {"no": 4, "code": "CONF", "name": "Christian ZOCLI", "poste": "Responsable Conformité & Performance",
     "direction": "Cabinet Direction Exécutive", "superior": "Directeur Exécutif",
     "attachment": "", "block": "A",
     "activities": "Coordination Système Management Qualité; Appui au développement et exécution de projets; Appui aux activités liées au Développement Durable; Reporting institutionnel et appui à la Direction Exécutive",
     "acbf": "1,2,4,7,14", "axes": "AXE 4, AXE 5",
     "sheet": "PTA_04_Conformite_Performance"},
    {"no": 5, "code": "MEAL", "name": "Alexandre KANGA", "poste": "Responsable Données et Suivi-évaluation",
     "direction": "Cabinet Direction Exécutive", "superior": "Directeur Exécutif",
     "attachment": "", "block": "A",
     "activities": "Gestion des données; Suivi évaluation redevabilité et apprentissage; Appui au développement et exécution de projets",
     "acbf": "4,5,8,13", "axes": "AXE 4, AXE 5",
     "sheet": "PTA_05_Donnees_MEAL"},
    {"no": 6, "code": "NUM", "name": "Nicaise KOUAKOU", "poste": "Responsable Développement Numérique et Innovation",
     "direction": "Cabinet Direction Exécutive", "superior": "Directeur Exécutif",
     "attachment": "", "block": "A",
     "activities": "Gestion des actifs TIC; Développement et mise en œuvre de nouveaux applicatifs; Cybersécurité",
     "acbf": "8,5,4", "axes": "AXE 5, AXE 4",
     "sheet": "PTA_06_Numerique_Innovation"},
    {"no": 7, "code": "COM", "name": "Stephanie Nzickonan", "poste": "Responsable Communication",
     "direction": "Cabinet Direction Exécutive", "superior": "Directeur Exécutif",
     "attachment": "", "block": "A",
     "activities": "Développement et mise en œuvre des activités de communication; Interface avec les journalistes; Coordination de la communication autour des événements",
     "acbf": "9,4,13", "axes": "AXE 2, AXE 4, AXE 5",
     "sheet": "PTA_07_Communication"},
    {"no": 8, "code": "ADX", "name": "Mariam Ba Coulibaly", "poste": "Assistante du Directeur Exécutif",
     "direction": "Cabinet Direction Exécutive", "superior": "Directeur Exécutif",
     "attachment": "", "block": "A",
     "activities": "Assistance aux activités de gestion de la Direction Exécutive; Interface entre la direction et les parties prenantes; Gestion administrative de la direction (courriers, comptes rendus AG…)",
     "acbf": "7,1,2", "axes": "AXE 4",
     "sheet": "PTA_08_Assistante_DEx"},
    {"no": 9, "code": "ASS", "name": "Valentin Yao", "poste": "Coordonnateur Senior Assainissement",
     "direction": "Direction des Services aux Membres et des Programmes", "superior": "DSMP",
     "attachment": "", "block": "B",
     "activities": "Développement et mise en œuvre programmes assainissement; Appui au CST (GS et SC du CS); Partenariat Assainissement",
     "acbf": "3,4,13", "axes": "AXE 1, AXE 2, AXE 3",
     "sheet": "PTA_09_Coord_Assainissement"},
    {"no": 10, "code": "EAU", "name": "Dr Hemez Kouassi", "poste": "Coordonnateur Eau",
     "direction": "Direction des Services aux Membres et des Programmes", "superior": "DSMP",
     "attachment": "", "block": "B",
     "activities": "Développement et mise en œuvre programmes Eau; Appui au CST (GS et SC du CS); Partenariat Eau",
     "acbf": "3,4,13", "axes": "AXE 1, AXE 2, AXE 3",
     "sheet": "PTA_10_Coord_Eau"},
    {"no": 11, "code": "GEN", "name": "Dr Leticia Ackun", "poste": "Coordonnatrice Senior Genre et Réseaux",
     "direction": "Direction des Services aux Membres et des Programmes", "superior": "DSMP",
     "attachment": "", "block": "B",
     "activities": "Développement et mise en œuvre de programme genre; Développement Recherche et suivi de partenariat réseaux; Coordination et développement des réseaux professionnels WASH",
     "acbf": "3,10,14,13", "axes": "AXE 1, AXE 2, AXE 3",
     "sheet": "PTA_11_Genre_Reseaux"},
    {"no": 12, "code": "KNOW", "name": "Djalia Umutangampundu", "poste": "Responsable projets, gestion et partage de connaissances",
     "direction": "Direction des Services aux Membres et des Programmes", "superior": "DSMP",
     "attachment": "", "block": "B",
     "activities": "Développement et suivi de projets; Gestion et partage des connaissances; Développement et suivi des réseaux des jeunes; Relations avec les Académies; Appui aux activités de gestion des données",
     "acbf": "3,13,4,10", "axes": "AXE 1, AXE 2, AXE 5",
     "sheet": "PTA_12_Projets_Connaissances"},
    {"no": 13, "code": "MEMB", "name": "Micheline Lawson", "poste": "Responsable événements et services aux membres",
     "direction": "Direction des Services aux Membres et des Programmes", "superior": "DSMP",
     "attachment": "", "block": "B",
     "activities": "Développement du réseau des membres; Renforcement de l'engagement des membres; Développement de services à valeur ajoutée; Appui et organisation des événements",
     "acbf": "10,3,9", "axes": "AXE 2, AXE 3",
     "sheet": "PTA_13_Evenements_Membres"},
    {"no": 14, "code": "SPON", "name": "Kalou Aimé Digbeu", "poste": "Responsable Expositions et sponsoring",
     "direction": "Direction des Services aux Membres et des Programmes", "superior": "DSMP",
     "attachment": "", "block": "B",
     "activities": "Développement du sponsoring (JPO, annuaires, AfWASAnews…); Appui à l'organisation des JPO et des expositions",
     "acbf": "11,3,9", "axes": "AXE 3, AXE 2",
     "sheet": "PTA_14_Expositions_Sponsoring"},
    {"no": 15, "code": "PROJASS", "name": "Julian Musime", "poste": "Chargé de projets assainissement",
     "direction": "Direction des Services aux Membres et des Programmes", "superior": "Coordonnateur Senior Assainissement",
     "attachment": "", "block": "B",
     "activities": "Gestion et mise en œuvre projets assainissement; Appui au président du CST; Appui aux activités AAEA des régions SUD-EST",
     "acbf": "3,4,10", "axes": "AXE 1, AXE 2",
     "sheet": "PTA_15_Charge_Projets_Assainissement"},
    {"no": 16, "code": "ASM", "name": "Khady Dankoulou", "poste": "Assistante DSMP Services aux Membres",
     "direction": "Direction des Services aux Membres et des Programmes", "superior": "DSMP",
     "attachment": "", "block": "B",
     "activities": "Assistance au DSMP pour les activités des services aux membres; Appui au recouvrement cotisations et AGR",
     "acbf": "10,6", "axes": "AXE 2, AXE 4",
     "sheet": "PTA_16_Assistante_DSMP_Membres"},
    {"no": 17, "code": "ASPP", "name": "Benedicte Kanga", "poste": "Assistante DSMP Programmes, Projets et Partenariats",
     "direction": "Direction des Services aux Membres et des Programmes", "superior": "DSMP",
     "attachment": "", "block": "B",
     "activities": "Assistance au DSMP pour les activités relatives aux programmes, projets et partenariats; Appui aux activités de suivi-évaluation de la DSMP; Appui au recouvrement cotisations et AGR",
     "acbf": "3,4,10", "axes": "AXE 2, AXE 4",
     "sheet": "PTA_17_Assistante_DSMP_Programmes"},
    {"no": 18, "code": "RH", "name": "Emmanuel Kouadio", "poste": "Responsable des ressources humaines",
     "direction": "Direction Administrative et Financière", "superior": "DAF",
     "attachment": "", "block": "C",
     "activities": "Organisation des recrutements; Développement des compétences; Gestion administrative et sociale",
     "acbf": "5,7", "axes": "AXE 4",
     "sheet": "PTA_18_RH"},
    {"no": 19, "code": "ARH", "name": "Corine Assienin", "poste": "Assistante Ressources Humaines",
     "direction": "Direction Administrative et Financière", "superior": "Responsable RH",
     "attachment": "", "block": "C",
     "activities": "Appui au RH dans ses activités; Gestion des chauffeurs; Gestion administrative des requêtes spécifiques du staff (attestations, domiciliation bancaire…)",
     "acbf": "5,7", "axes": "AXE 4",
     "sheet": "PTA_19_Assistante_RH"},
    {"no": 20, "code": "FIN", "name": "Sonia Nguessan", "poste": "Responsable comptable et finance",
     "direction": "Direction Administrative et Financière", "superior": "DAF",
     "attachment": "", "block": "C",
     "activities": "Gestion de la comptabilité; Suivi de la trésorerie; Suivi de la facturation; Appui aux audits financiers",
     "acbf": "6,7,12", "axes": "AXE 4",
     "sheet": "PTA_20_Comptable_Finance"},
    {"no": 21, "code": "TRES", "name": "Vanessa Tihi", "poste": "Comptable Senior en charge de la Trésorerie",
     "direction": "Direction Administrative et Financière", "superior": "Responsable comptable et finance",
     "attachment": "", "block": "C",
     "activities": "Gestion de paiement; Suivi des comptes bancaires; Appui aux audits et à la tenue de la comptabilité volet trésorerie",
     "acbf": "6,7", "axes": "AXE 4",
     "sheet": "PTA_21_Tresorerie"},
    {"no": 22, "code": "ACF", "name": "Franc Mabio", "poste": "Assistant comptable",
     "direction": "Direction Administrative et Financière", "superior": "Responsable comptable et finance",
     "attachment": "", "block": "C",
     "activities": "Gestion de la facturation; Tenue de la comptabilité fournisseurs et clients",
     "acbf": "6,7", "axes": "AXE 4",
     "sheet": "PTA_22_Assistant_Comptable"},
    {"no": 23, "code": "ATRES", "name": "Edwidge Gueu", "poste": "Assistante comptable volet trésorerie",
     "direction": "Direction Administrative et Financière", "superior": "Comptable Senior Trésorerie",
     "attachment": "", "block": "C",
     "activities": "Appui à la gestion des paiements; Appui au suivi des comptes bancaires",
     "acbf": "6,7", "axes": "AXE 4",
     "sheet": "PTA_23_Assistante_Tresorerie"},
    {"no": 24, "code": "AGR", "name": "Théodora Kouakou", "poste": "Assistante comptable services aux membres et AGR",
     "direction": "Direction Administrative et Financière", "superior": "Responsable comptable et finance",
     "attachment": "", "block": "C",
     "activities": "Appui facturation; Appui recouvrement cotisations et AGR",
     "acbf": "6,10", "axes": "AXE 2, AXE 4",
     "sheet": "PTA_24_Comptable_Membres_AGR"},
    {"no": 25, "code": "LOG", "name": "Amos Yao", "poste": "Responsable Logistique et Achats",
     "direction": "Direction Administrative et Financière", "superior": "DAF",
     "attachment": "", "block": "C",
     "activities": "Gestion du patrimoine; Gestion des achats; Relation avec les fournisseurs",
     "acbf": "7,6", "axes": "AXE 4",
     "sheet": "PTA_25_Logistique_Achats"},
    {"no": 26, "code": "CLOG", "name": "Abdoulaye Fadiga", "poste": "Chargé Logistique et Achats",
     "direction": "Direction Administrative et Financière", "superior": "Responsable Logistique et Achats",
     "attachment": "", "block": "C",
     "activities": "Appui à la gestion du patrimoine; Appui aux achats; Gestion parc automobile",
     "acbf": "7", "axes": "AXE 4",
     "sheet": "PTA_26_Charge_Logistique_Achats"},
    {"no": 27, "code": "CHAUF1", "name": "Mathieu Kouakou", "poste": "Chauffeur",
     "direction": "Direction Administrative et Financière", "superior": "Responsable Logistique et Achats",
     "attachment": "Gestion administrative via Assistante RH", "block": "C",
     "activities": "Assure les courses; Appui à la gestion du parc automobile",
     "acbf": "7", "axes": "",
     "sheet": "PTA_27_Chauffeur_1"},
    {"no": 28, "code": "CHAUF2", "name": "Dominique Diézahi", "poste": "Chauffeur",
     "direction": "Direction Administrative et Financière", "superior": "Responsable Logistique et Achats",
     "attachment": "Gestion administrative via Assistante RH", "block": "C",
     "activities": "Assure les courses; Appui à la gestion du parc automobile",
     "acbf": "7", "axes": "",
     "sheet": "PTA_28_Chauffeur_2"},
]


# ============================================================
# HELPER FUNCTIONS
# ============================================================

def apply_header_style(ws, row, max_col, fill=FILL_HEADER, font=FONT_HEADER):
    """Apply header styling to a row."""
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = fill
        cell.font = font
        cell.alignment = ALIGN_CENTER
        cell.border = THIN_BORDER

def apply_data_style(ws, row, max_col, alt=False):
    """Apply data row styling."""
    fill = FILL_LIGHT_GRAY if alt else FILL_WHITE
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = fill
        cell.font = FONT_BODY
        cell.alignment = ALIGN_LEFT
        cell.border = THIN_BORDER

def set_col_widths(ws, widths):
    """Set column widths from a dict {col_index: width}."""
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w

def write_title(ws, row, col, text, merge_end_col=None):
    """Write a title/subtitle."""
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = FONT_TITLE
    cell.alignment = ALIGN_TITLE
    if merge_end_col:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=merge_end_col)

def write_subtitle(ws, row, col, text, merge_end_col=None):
    """Write a subtitle."""
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = FONT_SUBTITLE
    cell.alignment = ALIGN_TITLE
    if merge_end_col:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=merge_end_col)

def write_info_block(ws, start_row, member_info):
    """Write the identification block at top of individual PTA sheets."""
    fields = [
        ("Nom et prénoms", member_info["name"]),
        ("Poste", member_info["poste"]),
        ("Direction / unité", member_info["direction"]),
        ("Supérieur hiérarchique", member_info["superior"]),
        ("Période du PTA", "Avril – Décembre 2026"),
        ("Rôle principal du poste", member_info["activities"]),
        ("Axes stratégiques principalement concernés", member_info["axes"]),
        ("Domaines ACBF principalement concernés", member_info["acbf"]),
    ]
    for i, (label, value) in enumerate(fields):
        r = start_row + i
        c_label = ws.cell(row=r, column=1, value=label)
        c_label.font = FONT_BODY_BOLD
        c_label.fill = FILL_LIGHT_BLUE
        c_label.alignment = ALIGN_LEFT
        c_label.border = THIN_BORDER
        c_val = ws.cell(row=r, column=2, value=value)
        c_val.font = FONT_BODY
        c_val.alignment = ALIGN_LEFT_TOP
        c_val.border = THIN_BORDER
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=10)
    return start_row + len(fields) + 1

def apply_status_format(cell, status):
    """Apply conditional formatting for status cells."""
    if status in STATUS_FILLS:
        cell.fill = STATUS_FILLS[status]
        cell.font = STATUS_FONTS.get(status, FONT_BODY)

PTA_COLS = [
    "N°", "Code PTA", "Axe stratégique principal", "Axe(s) secondaire(s)",
    "Domaine ACBF", "Livrable ACBF associé", "Objectif annuel", "Activité PTA",
    "Tâches détaillées", "Livrable attendu", "Responsable principal", "Contributeur(s)",
    "Validateur", "Date début", "Date fin", "Durée estimée", "Priorité",
    "Indicateur de performance", "Source de vérification", "Statut",
    "Taux d'avancement", "Risque / contrainte", "Commentaires"
]

CONSOLIDATED_COLS = [
    "N°", "Code PTA", "Nom du responsable", "Poste", "Direction / unité",
    "Axe stratégique principal", "Axe(s) secondaire(s)", "Domaine ACBF",
    "Livrable ACBF associé", "Objectif annuel", "Activité PTA", "Tâches détaillées",
    "Livrable attendu", "Contributeur(s)", "Validateur", "Date début", "Date fin",
    "Durée estimée", "Priorité", "Indicateur de performance", "Source de vérification",
    "Statut", "Taux d'avancement", "Risque / contrainte", "Commentaires"
]

GANTT_COLS = [
    "N°", "Code PTA", "Responsable", "Activité PTA", "Date début", "Date fin",
    "Durée", "Statut", "Priorité",
    "Avril 2026", "Mai 2026", "Juin 2026", "Juillet 2026", "Août 2026",
    "Septembre 2026", "Octobre 2026", "Novembre 2026", "Décembre 2026"
]


# ============================================================
# ACBF REFERENCE DATA
# ============================================================

ACBF_DOMAINS = [
    (1, "Governance & Organizational Structure",
     [("1.1", "Constitutive documents", "Documents constitutifs de l'AAEA (statuts, règlement intérieur)", "Cabinet DEx", "CONF", "Copies certifiées", "Haute", "Disponible"),
      ("1.2", "Governance manual or Board Charter", "Manuel de gouvernance ou Charte du Conseil d'Administration", "Cabinet DEx", "CONF", "Document validé", "Haute", "Disponible"),
      ("1.3", "List of Board members with roles and terms of office", "Liste des membres du CA avec rôles et mandats", "Cabinet DEx", "CONF", "Liste actualisée", "Haute", "Disponible"),
      ("1.4", "Board meeting minutes for the last two years", "PV des réunions du CA (2 dernières années)", "Cabinet DEx", "ADX", "PV signés", "Haute", "Disponible"),
      ("1.5", "Organizational structure chart", "Organigramme institutionnel de l'AAEA", "Cabinet DEx", "CONF", "Organigramme validé", "Haute", "Disponible"),
      ("1.6", "Organizational policies", "Politiques institutionnelles (délégation de pouvoir, conflit d'intérêts, code d'éthique)", "Cabinet DEx", "CONF", "Documents validés", "Haute", "À compléter")]),

    (2, "Strategic & Operational Planning",
     [("2.1", "Current Strategic Plan", "Plan stratégique AAEA 2026–2030", "Cabinet DEx", "DEX", "Document validé", "Haute", "Disponible"),
      ("2.2", "Annual Work Plans (last 2-3 years)", "PTA annuels des 2-3 dernières années", "Toutes", "CONF", "Fichiers PTA", "Haute", "En cours"),
      ("2.3", "Annual performance reports", "Rapports annuels de performance", "Toutes", "CONF", "Rapports", "Haute", "À produire"),
      ("2.4", "Theory of Change / Results Framework", "Théorie du changement et cadre de résultats", "Cabinet DEx", "MEAL", "Document validé", "Moyenne", "En cours"),
      ("2.5", "Partnership strategy or collaboration framework", "Stratégie de partenariat", "DSMP", "DSMP", "Document validé", "Moyenne", "À produire")]),

    (3, "Program & Project Management",
     [("3.1", "List of ongoing and completed programs/projects", "Liste des programmes et projets en cours et terminés", "DSMP", "DSMP", "Liste mise à jour", "Haute", "À actualiser"),
      ("3.2", "Project proposals submitted", "Propositions de projets soumises", "DSMP", "DSMP", "Fichiers propositions", "Haute", "À produire"),
      ("3.3", "Project performance reports", "Rapports de performance des projets", "DSMP", "MEAL", "Rapports validés", "Haute", "En cours"),
      ("3.4", "Monitoring tools, dashboards, project templates", "Outils de suivi, tableaux de bord, modèles de projets", "Cabinet DEx", "MEAL", "Fichiers outils", "Haute", "En cours"),
      ("3.5", "Program implementation guidelines or SOPs", "Guide d'implémentation des programmes / SOPs", "DSMP", "CONF", "Document validé", "Moyenne", "À produire")]),

    (4, "Monitoring, Evaluation, Accountability & Learning — MEAL",
     [("4.1", "MEAL policy or framework", "Politique ou cadre MEAL", "Cabinet DEx", "MEAL", "Document validé", "Haute", "En cours"),
      ("4.2", "MEAL plans for key projects", "Plans MEAL des projets clés", "DSMP", "MEAL", "Plans validés", "Haute", "À produire"),
      ("4.3", "Evaluation reports", "Rapports d'évaluation", "DSMP", "MEAL", "Rapports validés", "Moyenne", "À produire"),
      ("4.4", "Learning agenda or knowledge management guidelines", "Agenda d'apprentissage et guidelines KM", "Cabinet DEx", "KNOW", "Document validé", "Moyenne", "À produire"),
      ("4.5", "Data quality assurance procedures", "Procédures d'assurance qualité des données", "Cabinet DEx", "MEAL", "Document validé", "Haute", "En cours")]),

    (5, "Human Resources & Leadership",
     [("5.1", "HR policy manual", "Manuel de politiques RH", "DAF", "RH", "Document validé", "Haute", "Disponible"),
      ("5.2", "Staff list with roles, qualifications and tenure", "Liste du staff avec rôles, qualifications et ancienneté", "DAF", "RH", "Liste mise à jour", "Haute", "Disponible"),
      ("5.3", "Job descriptions for key roles", "Fiches de poste des postes clés", "DAF", "RH", "Fiches validées", "Haute", "Disponible"),
      ("5.4", "Performance appraisal tools and summaries", "Outils et synthèses d'évaluation du personnel", "DAF", "RH", "Documents validés", "Moyenne", "Disponible"),
      ("5.5", "Training and capacity-building records", "Registre des formations et développements de compétences", "DAF", "ARH", "Registre actualisé", "Moyenne", "À mettre à jour"),
      ("5.6", "Organizational culture surveys", "Enquêtes de culture organisationnelle", "DAF", "RH", "Rapports d'enquête", "Basse", "Non disponible")]),

    (6, "Financial Management & Compliance",
     [("6.1", "Audited financial statements (last 3 years)", "États financiers audités (3 dernières années)", "DAF", "FIN", "Rapports audités", "Haute", "Disponible"),
      ("6.2", "Current year budget and previous 2 years' budgets", "Budget de l'année en cours et des 2 années précédentes", "DAF", "FIN", "Documents validés", "Haute", "Disponible"),
      ("6.3", "Financial management policy and procedures manual", "Manuel de politiques et procédures financières", "DAF", "FIN", "Document validé", "Haute", "Disponible"),
      ("6.4", "Procurement policy and procedures", "Politique et procédures d'achat", "DAF", "LOG", "Document validé", "Haute", "Disponible"),
      ("6.5", "Internal audit reports", "Rapports d'audit interne", "DAF", "FIN", "Rapports", "Moyenne", "Non disponible"),
      ("6.6", "Compliance certificates", "Certificats de conformité", "DAF", "FIN", "Certificats", "Haute", "Disponible")]),

    (7, "Administrative & Operational Systems",
     [("7.1", "Operations manual or administration procedures", "Manuel d'opérations ou procédures administratives", "DAF", "DAF", "Document validé", "Haute", "Disponible"),
      ("7.2", "Procurement records", "Registres des achats", "DAF", "LOG", "Registres", "Moyenne", "Disponible"),
      ("7.3", "Asset register", "Registre des immobilisations", "DAF", "LOG", "Registre actualisé", "Haute", "À mettre à jour"),
      ("7.4", "Logistics and fleet management guidelines", "Guide de gestion logistique et du parc automobile", "DAF", "LOG", "Document validé", "Moyenne", "À produire"),
      ("7.5", "Risk management policy or risk register", "Politique de gestion des risques ou registre des risques", "Cabinet DEx", "CONF", "Document validé", "Haute", "À produire")]),

    (8, "ICT, Digital Systems & Infrastructure",
     [("8.1", "ICT policy", "Politique TIC", "Cabinet DEx", "NUM", "Document validé", "Haute", "Disponible"),
      ("8.2", "List of digital systems used", "Liste des systèmes numériques utilisés", "Cabinet DEx", "NUM", "Liste mise à jour", "Haute", "Disponible"),
      ("8.3", "Cybersecurity guidelines", "Directives de cybersécurité", "Cabinet DEx", "NUM", "Document validé", "Haute", "Disponible"),
      ("8.4", "ICT infrastructure inventory", "Inventaire de l'infrastructure TIC", "Cabinet DEx", "NUM", "Inventaire actualisé", "Moyenne", "Disponible"),
      ("8.5", "Website analytics, communication tools, digital engagement reports", "Analytiques web et rapports d'engagement numérique", "Cabinet DEx", "NUM", "Rapports", "Moyenne", "En cours")]),

    (9, "Communications, Advocacy & Visibility",
     [("9.1", "Communication strategy", "Stratégie de communication", "Cabinet DEx", "COM", "Document validé", "Haute", "Disponible"),
      ("9.2", "Advocacy strategy or messaging frameworks", "Stratégie de plaidoyer ou cadres de messages", "Cabinet DEx", "COM", "Document validé", "Haute", "Disponible"),
      ("9.3", "Branding guidelines", "Guide de marque et identité visuelle", "Cabinet DEx", "COM", "Document validé", "Moyenne", "Disponible"),
      ("9.4", "Samples of newsletters, publications, media engagement", "Exemples de newsletters, publications, engagement média", "Cabinet DEx", "COM", "Fichiers échantillons", "Moyenne", "Disponible"),
      ("9.5", "Social media analytics or reports", "Analytiques des réseaux sociaux", "Cabinet DEx", "COM", "Rapports", "Moyenne", "En cours")]),

    (10, "Membership & Stakeholder Management",
     [("10.1", "Membership policy and criteria", "Politique et critères d'adhésion", "DSMP", "MEMB", "Document validé", "Haute", "Disponible"),
      ("10.2", "Updated membership list", "Liste des membres mise à jour", "DSMP", "MEMB", "Base de données", "Haute", "Disponible"),
      ("10.3", "Membership benefits package or guidelines", "Guide des avantages membres", "DSMP", "MEMB", "Document validé", "Haute", "Disponible"),
      ("10.4", "Records of member engagement", "Registres d'engagement des membres", "DSMP", "MEMB", "Registres", "Moyenne", "À actualiser"),
      ("10.5", "Stakeholder engagement map", "Cartographie des parties prenantes", "DSMP", "DSMP", "Document validé", "Moyenne", "À produire")]),

    (11, "Sustainability, Resource Mobilization & Partnerships",
     [("11.1", "Resource mobilization strategy", "Stratégie de mobilisation des ressources", "DSMP", "DSMP", "Document validé", "Haute", "Disponible"),
      ("11.2", "Donor mapping or engagement plan", "Cartographie des bailleurs ou plan d'engagement", "DSMP", "DSMP", "Document validé", "Moyenne", "À produire"),
      ("11.3", "Grant proposals and fundraising materials", "Propositions de subvention et matériaux de collecte de fonds", "DSMP", "DSMP", "Fichiers", "Haute", "À produire"),
      ("11.4", "Records of past and current donor engagements", "Registres des engagements bailleurs passés et actuels", "DSMP", "DSMP", "Registres", "Moyenne", "À actualiser"),
      ("11.5", "Financial sustainability plan or revenue diversification models", "Plan de durabilité financière ou modèles de diversification des revenus", "Cabinet DEx", "DEX", "Document validé", "Haute", "À produire")]),

    (12, "Legal & Compliance",
     [("12.1", "Proof of legal registration", "Preuve d'enregistrement légal", "DAF", "DAF", "Document officiel", "Haute", "Disponible"),
      ("12.2", "Annual statutory filings", "Déclarations statutaires annuelles", "DAF", "FIN", "Documents", "Moyenne", "Disponible"),
      ("12.3", "Insurance certificates", "Certificats d'assurance", "DAF", "FIN", "Certificats", "Basse", "Non disponible"),
      ("12.4", "Partnership agreements / MoUs", "Accords de partenariat / MoUs", "Cabinet DEx", "DEX", "Accords signés", "Haute", "À actualiser"),
      ("12.5", "Licenses and regulatory compliance documents", "Licences et documents de conformité réglementaire", "DAF", "DAF", "Documents", "Haute", "Disponible")]),

    (13, "Research and Knowledge Management",
     [("13.1", "Project Document Knowledge Management", "Document de projet gestion des connaissances", "DSMP", "KNOW", "Document validé", "Moyenne", "Disponible"),
      ("13.2", "Strategy Document Knowledge Management", "Document de stratégie gestion des connaissances", "DSMP", "KNOW", "Document validé", "Moyenne", "Disponible"),
      ("13.3", "Research programs, strategy and templates", "Programmes de recherche, stratégie et modèles", "DSMP", "KNOW", "Documents validés", "Moyenne", "À produire"),
      ("13.4", "FIUWA-related documents", "Documents liés au FIUWA", "DSMP", "KNOW", "Documents", "Basse", "Disponible")]),

    (14, "Optional / Supporting Documents",
     [("14.1", "Staff or member satisfaction surveys", "Enquêtes de satisfaction du personnel ou des membres", "Toutes", "MEAL", "Rapports", "Basse", "À produire"),
      ("14.2", "Organizational risk assessments", "Évaluations des risques organisationnels", "Cabinet DEx", "CONF", "Document validé", "Moyenne", "À produire"),
      ("14.3", "Gender and inclusion policy", "Politique genre et inclusion", "DSMP", "GEN", "Document validé", "Moyenne", "Disponible"),
      ("14.4", "Organizational security policy", "Politique de sécurité organisationnelle", "DAF", "DAF", "Document validé", "Basse", "À produire"),
      ("14.5", "Benchmarking reports or accreditation documents", "Rapports de benchmarking ou documents d'accréditation", "Cabinet DEx", "CONF", "Documents", "Basse", "À produire")]),
]


# ============================================================
# STRATEGIC AXES DATA
# ============================================================

STRATEGIC_AXES = [
    ("AXE 1", "Renforcement des capacités",
     "Renforcer durablement les compétences techniques, managériales, institutionnelles et de plaidoyer des acteurs WASH en Afrique",
     "Professionnalisation accrue des ressources humaines WASH; Formation et certification de professionnels; Amélioration des performances des services; Renforcement des capacités internes de l'AAEA",
     "Nombre de professionnels formés et certifiés; Taux de satisfaction des bénéficiaires; Nombre de partenariats WOPs opérationnels; Nombre de formations dispensées",
     "DSMP; Cabinet DEx"),
    ("AXE 2", "Développement des services aux membres",
     "Structurer et déployer une offre de services intégrée, différenciée et à forte valeur ajoutée pour les membres et partenaires WASH",
     "Augmentation du recours aux services AAEA; Amélioration de la satisfaction des membres; Renforcement des performances des opérateurs appuyés",
     "Taux d'utilisation des services; Nombre d'institutions accompagnées; Niveau de satisfaction des membres; Évolution des performances mesurées via benchmarking",
     "DSMP; Cabinet DEx"),
    ("AXE 3", "Développement des partenariats",
     "Consolider, structurer et élargir les partenariats institutionnels, techniques et financiers de l'AAEA",
     "Portefeuille de partenariats diversifié et stratégique; Augmentation des ressources financières mobilisées; Mise en œuvre de projets multi-pays coordonnés",
     "Nombre de partenariats formalisés; Volumes de financements mobilisés; Nombre de projets conjoints multi-pays; Niveau d'alignement des partenariats",
     "DSMP; Cabinet DEx"),
    ("AXE 4", "Gouvernance et durabilité institutionnelle",
     "Consolider une gouvernance moderne, transparente et responsable, et assurer la durabilité financière et opérationnelle de l'AAEA",
     "Gouvernance alignée sur les standards internationaux; Autonomie financière accrue; Capacité renforcée de pilotage stratégique",
     "Part des ressources propres dans le budget; Taux de mise en œuvre du Plan stratégique; Régularité des audits; Niveau de conformité aux cadres de gouvernance",
     "Cabinet DEx; DAF"),
    ("AXE 5", "Données, innovation et transformation digitale",
     "Faire de la donnée, de l'innovation et du numérique des leviers structurants de transformation du secteur WASH en Afrique",
     "Amélioration de la disponibilité et qualité des données WASH; Recours accru à la prise de décision fondée sur des données; Positionnement de l'AAEA comme plateforme continentale de référence",
     "Nombre d'outils et plateformes numériques opérationnels; Fréquence et qualité des rapports de performance; Nombre d'institutions contributrices à l'observatoire WASH",
     "Cabinet DEx; DSMP"),
]


print("Phase 1: Data structures loaded.")
print(f"Team: {len(TEAM)} members")
print(f"ACBF Domains: {len(ACBF_DOMAINS)}")
print(f"Strategic Axes: {len(STRATEGIC_AXES)}")
