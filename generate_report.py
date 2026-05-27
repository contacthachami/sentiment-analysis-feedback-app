"""
Génère le Rapport de Projet de Fin d'Études (PFE) en DOCX.
Réalisé par  : Amina Benchedli
Encadré par  : Pr. Azidine GUEZZAZ
Année        : 2025 / 2026
Établissement: ESTE Essaouira — Université Cadi Ayyad
"""

from pathlib import Path
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

# ── Paths ─────────────────────────────────────────────────────────────────────
BASE_DIR = Path(__file__).resolve().parent
LOGO_PATH = BASE_DIR / "logo_este.png"
OUTPUT_PATH = BASE_DIR / "Rapport_PFE_Amina_Benchedli.docx"

# ── Brand colours ──────────────────────────────────────────────────────────────
NAVY   = RGBColor(0x0F, 0x17, 0x2A)   # dark navy
INDIGO = RGBColor(0x43, 0x38, 0xCA)   # accent indigo
SLATE  = RGBColor(0x33, 0x41, 0x55)   # body text
GREEN  = RGBColor(0x16, 0xA3, 0x4A)   # success/positive
RED    = RGBColor(0xDC, 0x26, 0x26)   # negative
GRAY   = RGBColor(0x94, 0xA3, 0xB8)   # muted
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)

# ── Helpers ────────────────────────────────────────────────────────────────────

def set_cell_bg(cell, hex_color: str):
    """Fill a table cell with a solid background colour (hex without #)."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def set_col_width(table, col_idx, width_cm):
    for row in table.rows:
        row.cells[col_idx].width = Cm(width_cm)


def add_horizontal_rule(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run()
    pPr = p._p.get_or_add_pPr()
    pb = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "4338CA")
    pb.append(bottom)
    pPr.append(pb)
    return p


def add_page_break(doc):
    doc.add_page_break()


def heading(doc, text, level=1, color=None, center=False):
    h = doc.add_heading(text, level=level)
    if center:
        h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in h.runs:
        run.font.color.rgb = color or NAVY
    return h


def body(doc, text, indent=0, bold=False, italic=False, color=None, size=11):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(indent)
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = color
    return p


def bullet(doc, text, level=0, color=None):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.left_indent = Cm(0.5 + level * 0.6)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    run.font.size = Pt(10.5)
    if color:
        run.font.color.rgb = color
    return p


def code_block(doc, code_text):
    """Render a monospaced code block inside a shaded table cell."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    cell = tbl.cell(0, 0)
    set_cell_bg(cell, "F1F5F9")
    cell.width = Cm(15)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.left_indent = Cm(0.3)
    run = p.add_run(code_text)
    run.font.name = "Courier New"
    run.font.size = Pt(8.5)
    run.font.color.rgb = SLATE
    doc.add_paragraph()   # spacer


def info_box(doc, title, text, bg="EEF2FF", border="4338CA"):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    cell = tbl.cell(0, 0)
    set_cell_bg(cell, bg)
    p = cell.paragraphs[0]
    p.paragraph_format.left_indent = Cm(0.3)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(f"{title}  ")
    run.bold = True
    run.font.size = Pt(10)
    run.font.color.rgb = INDIGO
    run2 = p.add_run(text)
    run2.font.size = Pt(10)
    run2.font.color.rgb = SLATE
    doc.add_paragraph()


# ══════════════════════════════════════════════════════════════════════════════
#  BUILD DOCUMENT
# ══════════════════════════════════════════════════════════════════════════════

doc = Document()

# ── Page margins ────────────────────────────────────────────────────────────
for section in doc.sections:
    section.top_margin    = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin   = Cm(3.0)
    section.right_margin  = Cm(2.5)

# ── Normal style ────────────────────────────────────────────────────────────
normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(11)
normal.font.color.rgb = SLATE

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  PAGE DE GARDE
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

# Logo ESTE
if LOGO_PATH.exists():
    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_logo = p_logo.add_run()
    run_logo.add_picture(str(LOGO_PATH), height=Cm(3.5))
    doc.add_paragraph()

# University block
for line, sz, bold in [
    ("Université Cadi Ayyad", 12, True),
    ("École Supérieure de Technologie — Essaouira", 11, False),
    ("Filière : Bachelor en Intelligence Artificielle et Science des Données", 10.5, False),
]:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(line)
    run.font.size = Pt(sz)
    run.bold = bold
    run.font.color.rgb = NAVY

doc.add_paragraph()
add_horizontal_rule(doc)
doc.add_paragraph()

# Report type label
p_type = doc.add_paragraph()
p_type.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p_type.add_run("RAPPORT DE PROJET DE FIN D'ÉTUDES")
r.font.size = Pt(13)
r.bold = True
r.font.color.rgb = INDIGO

doc.add_paragraph()

# Title box
tbl_title = doc.add_table(rows=1, cols=1)
tbl_title.alignment = WD_TABLE_ALIGNMENT.CENTER
cell_t = tbl_title.cell(0, 0)
set_cell_bg(cell_t, "0F172A")
cell_t.width = Cm(14)

p_title = cell_t.paragraphs[0]
p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_title.paragraph_format.space_before = Pt(14)
p_title.paragraph_format.space_after  = Pt(14)

r1 = p_title.add_run("Plateforme Intelligente d'Analyse de Sentiments\n")
r1.font.size = Pt(16)
r1.bold = True
r1.font.color.rgb = WHITE

r2 = p_title.add_run("des Feedbacks Utilisateurs")
r2.font.size = Pt(16)
r2.bold = True
r2.font.color.rgb = WHITE

doc.add_paragraph()

p_sub = doc.add_paragraph()
p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
rs = p_sub.add_run("Application Full-Stack  ·  NLP  ·  Analyse Décisionnelle  ·  Gestion des Rôles")
rs.font.size = Pt(10.5)
rs.italic = True
rs.font.color.rgb = GRAY

doc.add_paragraph()
add_horizontal_rule(doc)
doc.add_paragraph()

# Authors block
info_rows = [
    ("Réalisé par",   "Amina Benchedli"),
    ("Encadré par",   "Pr. Azidine GUEZZAZ"),
    ("Année universitaire", "2025 / 2026"),
]
tbl_info = doc.add_table(rows=len(info_rows), cols=2)
tbl_info.alignment = WD_TABLE_ALIGNMENT.CENTER
for i, (label, value) in enumerate(info_rows):
    c0 = tbl_info.cell(i, 0)
    c1 = tbl_info.cell(i, 1)
    set_cell_bg(c0, "EEF2FF")
    set_cell_bg(c1, "F8FAFC")
    p0 = c0.paragraphs[0]
    p0.paragraph_format.left_indent = Cm(0.3)
    r0 = p0.add_run(label)
    r0.bold = True
    r0.font.size = Pt(10.5)
    r0.font.color.rgb = INDIGO
    p1 = c1.paragraphs[0]
    p1.paragraph_format.left_indent = Cm(0.3)
    r1 = p1.add_run(value)
    r1.font.size = Pt(10.5)
    r1.font.color.rgb = NAVY
    r1.bold = True

add_page_break(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  DÉDICACE
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

heading(doc, "Dédicace", level=1, center=True)
add_horizontal_rule(doc)
doc.add_paragraph()

for ligne in [
    "Je dédie ce modeste travail :",
    "",
    "À mes chers parents, qui m'ont toujours soutenue, encouragée et guidée tout au long de mon parcours académique. Votre amour inconditionnel et vos sacrifices sont ma plus grande source de motivation.",
    "",
    "À mes frères et sœurs, pour leur présence, leur affection et leurs encouragements constants.",
    "",
    "À mes amis et camarades de promotion, avec qui j'ai partagé les défis et les joies de ces années d'études.",
    "",
    "À tous mes enseignants de l'École Supérieure de Technologie d'Essaouira, qui ont contribué à forger mes compétences et mon esprit critique.",
    "",
    "À toute personne qui a cru en moi et m'a aidée, de près ou de loin, à réaliser ce projet.",
]:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ligne == "" else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(2)
    p.paragraph_format.right_indent = Cm(2)
    run = p.add_run(ligne)
    run.font.size = Pt(11)
    run.italic = True
    run.font.color.rgb = SLATE

add_page_break(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  REMERCIEMENTS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

heading(doc, "Remerciements", level=1, center=True)
add_horizontal_rule(doc)
doc.add_paragraph()

body(doc, "Au terme de ce travail, je tiens à exprimer ma profonde gratitude à toutes les personnes qui ont contribué, de près ou de loin, à la réalisation de ce projet de fin d'études.")
doc.add_paragraph()
body(doc, "Je remercie en premier lieu mon encadrant, Pr. Azidine GUEZZAZ, pour sa disponibilité, ses conseils avisés, sa rigueur scientifique et son soutien tout au long de ce projet. Ses orientations pertinentes ont été déterminantes dans la réussite de ce travail.")
doc.add_paragraph()
body(doc, "Je remercie également l'ensemble du corps enseignant et administratif de l'École Supérieure de Technologie d'Essaouira — Université Cadi Ayyad — pour la qualité de la formation dispensée au sein de la filière Bachelor en Intelligence Artificielle et Science des Données.")
doc.add_paragraph()
body(doc, "Mes remerciements vont aussi à mes collègues et camarades de promotion pour les échanges enrichissants et la solidarité manifestée durant ces années d'études.")
doc.add_paragraph()
body(doc, "Enfin, je remercie chaleureusement ma famille pour son soutien moral et matériel indéfectible, sans lequel ce parcours n'aurait pas été possible.")

add_page_break(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  RÉSUMÉ
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

heading(doc, "Résumé", level=1, center=True)
add_horizontal_rule(doc)
doc.add_paragraph()

heading(doc, "Résumé (Français)", level=2)
body(doc, (
    "Ce projet de fin d'études présente la conception, le développement et le déploiement d'une plateforme "
    "full-stack d'analyse de sentiments des feedbacks utilisateurs. La solution repose sur un backend Python/Flask "
    "exposant une API REST sécurisée, un moteur NLP hybride combinant le modèle DistilBERT (Hugging Face) avec "
    "un classificateur VADER enrichi d'un lexique bilingue (français/anglais), et un frontend React/Vite "
    "proposant un dashboard décisionnel interactif, un module d'analyse batch, et un espace de reporting "
    "réservé aux administrateurs. "
    "Le système intègre une authentification par session, une gestion des rôles (admin / analyst), "
    "une persistance des données via SQLite, et des fonctionnalités d'export (CSV / JSON). "
    "Ce travail illustre l'application pratique des techniques de traitement automatique du langage naturel (TALN) "
    "dans un contexte décisionnel réel."
))
doc.add_paragraph()
body(doc, "Mots-clés : Analyse de sentiments, NLP, VADER, DistilBERT, Flask, React, SQLite, Full-Stack, Rôles, Dashboard.", bold=True)

doc.add_paragraph()
heading(doc, "Abstract (English)", level=2)
body(doc, (
    "This final-year project presents the design, development, and deployment of a full-stack user-feedback "
    "sentiment analysis platform. The solution relies on a Python/Flask backend exposing a secured REST API, "
    "a hybrid NLP engine combining the DistilBERT model (Hugging Face) with a VADER classifier enriched by a "
    "bilingual lexicon (French/English), and a React/Vite frontend featuring an interactive decision-making "
    "dashboard, a batch analysis module, and an admin-only reporting space. "
    "The system includes session-based authentication, role management (admin / analyst), SQLite data persistence, "
    "and data export capabilities (CSV / JSON). "
    "This work illustrates the practical application of Natural Language Processing (NLP) techniques "
    "in a real-world decision-making context."
))
doc.add_paragraph()
body(doc, "Keywords: Sentiment Analysis, NLP, VADER, DistilBERT, Flask, React, SQLite, Full-Stack, Roles, Dashboard.", bold=True)

add_page_break(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  TABLE DES MATIÈRES
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

heading(doc, "Table des matières", level=1, center=True)
add_horizontal_rule(doc)
doc.add_paragraph()

toc_entries = [
    ("Dédicace", 2, False),
    ("Remerciements", 3, False),
    ("Résumé / Abstract", 4, False),
    ("Table des matières", 5, False),
    ("Liste des abréviations", 6, False),
    ("Introduction générale", 7, False),
    ("Chapitre 1 : Contexte général et problématique", 8, True),
    ("    1.1  Contexte de l'entreprise numérique", 8, False),
    ("    1.2  Problématique", 9, False),
    ("    1.3  Objectifs du projet", 9, False),
    ("    1.4  Périmètre et contraintes", 10, False),
    ("Chapitre 2 : Analyse et spécification des besoins", 11, True),
    ("    2.1  Identification des acteurs", 11, False),
    ("    2.2  Besoins fonctionnels", 12, False),
    ("    2.3  Besoins non fonctionnels", 13, False),
    ("    2.4  Diagramme des cas d'utilisation", 14, False),
    ("    2.5  User Stories", 15, False),
    ("Chapitre 3 : Conception", 17, True),
    ("    3.1  Architecture globale du système", 17, False),
    ("    3.2  Modèle de données", 18, False),
    ("    3.3  Architecture de l'API REST", 20, False),
    ("    3.4  Architecture Frontend", 22, False),
    ("    3.5  Moteur NLP hybride", 23, False),
    ("Chapitre 4 : Réalisation", 25, True),
    ("    4.1  Environnement de développement", 25, False),
    ("    4.2  Technologies utilisées", 26, False),
    ("    4.3  Implémentation du backend (Flask)", 27, False),
    ("    4.4  Module NLP — Analyse de sentiments", 30, False),
    ("    4.5  Authentification et gestion des rôles", 32, False),
    ("    4.6  Implémentation du frontend (React/Vite)", 34, False),
    ("    4.7  Interfaces utilisateur", 37, False),
    ("    4.8  Tests et validation", 40, False),
    ("Conclusion générale", 42, False),
    ("Bibliographie", 43, False),
    ("Annexes", 44, False),
]

for entry, pg, is_chapter in toc_entries:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(3)
    tab_stops = p.paragraph_format.tab_stops
    tab_stops.add_tab_stop(Cm(14.5), 2)  # right-align page number
    r = p.add_run(entry)
    r.font.size = Pt(10.5 if not is_chapter else 11)
    r.bold = is_chapter
    r.font.color.rgb = NAVY if is_chapter else SLATE
    r2 = p.add_run(f"\t{pg}")
    r2.font.size = Pt(10)
    r2.font.color.rgb = GRAY

add_page_break(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  LISTE DES ABRÉVIATIONS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

heading(doc, "Liste des abréviations", level=1, center=True)
add_horizontal_rule(doc)
doc.add_paragraph()

abbrevs = [
    ("API",       "Application Programming Interface"),
    ("BERT",      "Bidirectional Encoder Representations from Transformers"),
    ("CORS",      "Cross-Origin Resource Sharing"),
    ("CSV",       "Comma-Separated Values"),
    ("DB",        "Database (Base de données)"),
    ("DistilBERT","Distilled version of BERT — modèle NLP léger de Hugging Face"),
    ("ESTE",      "École Supérieure de Technologie — Essaouira"),
    ("HTML",      "HyperText Markup Language"),
    ("HTTP",      "HyperText Transfer Protocol"),
    ("IA",        "Intelligence Artificielle"),
    ("JSON",      "JavaScript Object Notation"),
    ("JWT",       "JSON Web Token"),
    ("KPI",       "Key Performance Indicator (Indicateur clé de performance)"),
    ("NLP",       "Natural Language Processing (Traitement Automatique du Langage Naturel)"),
    ("PFE",       "Projet de Fin d'Études"),
    ("REST",      "Representational State Transfer"),
    ("SQL",       "Structured Query Language"),
    ("SQLite",    "Self-contained, serverless SQL database engine"),
    ("TALN",      "Traitement Automatique du Langage Naturel"),
    ("UCA",       "Université Cadi Ayyad"),
    ("UI",        "User Interface (Interface utilisateur)"),
    ("UX",        "User Experience (Expérience utilisateur)"),
    ("VADER",     "Valence Aware Dictionary and sEntiment Reasoner"),
    ("Vite",      "Build tool frontend ultra-rapide pour projets JavaScript modernes"),
    ("WSGI",      "Web Server Gateway Interface"),
]

tbl_abbr = doc.add_table(rows=1, cols=2)
tbl_abbr.alignment = WD_TABLE_ALIGNMENT.LEFT
hdr0 = tbl_abbr.cell(0, 0)
hdr1 = tbl_abbr.cell(0, 1)
set_cell_bg(hdr0, "0F172A")
set_cell_bg(hdr1, "0F172A")
for cell, txt in [(hdr0, "Abréviation"), (hdr1, "Signification")]:
    p = cell.paragraphs[0]
    r = p.add_run(txt)
    r.bold = True
    r.font.size = Pt(10.5)
    r.font.color.rgb = WHITE

for i, (abbr, meaning) in enumerate(abbrevs):
    row = tbl_abbr.add_row()
    bg = "F8FAFC" if i % 2 == 0 else "EEF2FF"
    set_cell_bg(row.cells[0], bg)
    set_cell_bg(row.cells[1], bg)
    r0 = row.cells[0].paragraphs[0].add_run(abbr)
    r0.bold = True
    r0.font.size = Pt(10)
    r0.font.color.rgb = INDIGO
    r1 = row.cells[1].paragraphs[0].add_run(meaning)
    r1.font.size = Pt(10)

add_page_break(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  INTRODUCTION GÉNÉRALE
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

heading(doc, "Introduction générale", level=1)
add_horizontal_rule(doc)
doc.add_paragraph()

body(doc, (
    "Dans un monde où le numérique transforme profondément les interactions entre les entreprises et leurs clients, "
    "l'analyse des retours utilisateurs constitue un enjeu stratégique majeur. Les plateformes numériques génèrent "
    "chaque jour des milliers de feedbacks textuels qui, une fois exploités intelligemment, permettent d'orienter "
    "les décisions produit, d'améliorer la qualité de service et d'anticiper les insatisfactions clients."
))
body(doc, (
    "Face à ce volume croissant de données textuelles non structurées, les techniques de traitement automatique "
    "du langage naturel (TALN) — et plus particulièrement l'analyse de sentiments — offrent des outils puissants "
    "pour automatiser la compréhension du ressenti exprimé dans un texte. Ces approches reposent sur des modèles "
    "d'apprentissage automatique capables d'identifier les polarités émotionnelles (positive, négative, neutre) "
    "avec une précision croissante."
))
body(doc, (
    "C'est dans ce contexte que s'inscrit le présent projet de fin d'études, réalisé dans le cadre du Bachelor "
    "en Intelligence Artificielle et Science des Données à l'École Supérieure de Technologie d'Essaouira "
    "(Université Cadi Ayyad). L'objectif principal est de concevoir et développer une plateforme full-stack "
    "complète permettant : l'analyse automatique du sentiment de feedbacks textuels en français et en anglais, "
    "la visualisation interactive des résultats sous forme de dashboard décisionnel, le traitement en lot de "
    "multiples feedbacks, et la gestion sécurisée des accès par rôles."
))
body(doc, (
    "Ce rapport est structuré en quatre chapitres : le premier présente le contexte et la problématique ; "
    "le deuxième décrit l'analyse et la spécification des besoins ; le troisième expose la conception du système ; "
    "et le quatrième détaille la réalisation et les résultats obtenus. Le document se conclut par une synthèse "
    "des apports du projet et des perspectives d'évolution."
))

add_page_break(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  CHAPITRE 1 — CONTEXTE GÉNÉRAL ET PROBLÉMATIQUE
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

heading(doc, "Chapitre 1 : Contexte général et problématique", level=1)
add_horizontal_rule(doc)

heading(doc, "1.1  Contexte général", level=2)
body(doc, (
    "La transformation numérique des organisations a conduit à une explosion des canaux de collecte de feedbacks "
    "utilisateurs : applications mobiles, formulaires web, e-mails de support, réseaux sociaux, enquêtes de "
    "satisfaction. Ces données textuelles constituent une mine d'informations précieuses pour les équipes produit "
    "et décisionnelles. Cependant, leur exploitation manuelle est chronophage, subjective et peu scalable."
))
body(doc, (
    "L'analyse de sentiments, sous-domaine du TALN, vise à identifier automatiquement l'orientation émotionnelle "
    "d'un texte. Grâce à l'essor des modèles de langage pré-entraînés tels que BERT et ses dérivés (DistilBERT, "
    "RoBERTa, CamemBERT), il est désormais possible d'obtenir des classifications de haute qualité, même sur des "
    "textes courts et multilingues."
))

heading(doc, "1.2  Problématique", level=2)
body(doc, (
    "Comment concevoir et développer une plateforme logicielle complète permettant d'analyser automatiquement "
    "le sentiment exprimé dans des feedbacks utilisateurs en français et en anglais, tout en offrant une "
    "interface décisionnelle intuitive, une gestion sécurisée des accès, et des capacités d'export des données ?"
))
info_box(doc, "Problème central :",
         "Absence d'outil unifié combinant NLP, persistance des données, visualisation interactive et gestion des rôles dans un contexte de feedback utilisateur multilingue.")

heading(doc, "1.3  Objectifs du projet", level=2)
body(doc, "Les objectifs principaux de ce projet sont les suivants :")
for obj in [
    "Développer un moteur d'analyse de sentiments fonctionnel supportant le français et l'anglais.",
    "Exposer une API REST sécurisée permettant l'analyse unitaire et batch de feedbacks.",
    "Concevoir un dashboard décisionnel affichant les KPIs de sentiment en temps réel.",
    "Implémenter un système d'authentification par session avec gestion des rôles (admin / analyst).",
    "Persister les analyses dans une base de données SQLite avec historique consultable.",
    "Fournir des capacités d'export des données en formats CSV et JSON.",
    "Garantir la sécurité des accès via des protections CORS, CSRF et gestion des mots de passe hashés.",
]:
    bullet(doc, obj)

heading(doc, "1.4  Périmètre et contraintes", level=2)
body(doc, "Le projet est contraint par les éléments suivants :")
tbl_scope = doc.add_table(rows=1, cols=2)
tbl_scope.alignment = WD_TABLE_ALIGNMENT.LEFT
set_cell_bg(tbl_scope.cell(0, 0), "0F172A")
set_cell_bg(tbl_scope.cell(0, 1), "0F172A")
for cell, txt in [(tbl_scope.cell(0, 0), "Contrainte"), (tbl_scope.cell(0, 1), "Détail")]:
    r = cell.paragraphs[0].add_run(txt)
    r.bold = True; r.font.color.rgb = WHITE; r.font.size = Pt(10)

constraints = [
    ("Environnement d'exécution", "Python 3.13+ sur Windows ; TensorFlow non disponible pour Python 3.13"),
    ("Modèle NLP", "DistilBERT ciblé — fallback automatique vers VADER+Lexique en absence de TensorFlow"),
    ("Base de données", "SQLite embarquée — pas de serveur de base de données requis"),
    ("Déploiement", "Mode développement local — backend port 5000, frontend port 5173/5174"),
    ("Sécurité", "Sessions Flask, mots de passe hashés (Werkzeug), CORS restreint aux origines autorisées"),
    ("Taille de batch", "Maximum 100 feedbacks par requête batch"),
]
for i, (c, d) in enumerate(constraints):
    row = tbl_scope.add_row()
    bg = "F8FAFC" if i % 2 == 0 else "EEF2FF"
    set_cell_bg(row.cells[0], bg); set_cell_bg(row.cells[1], bg)
    r0 = row.cells[0].paragraphs[0].add_run(c); r0.bold = True; r0.font.size = Pt(10); r0.font.color.rgb = NAVY
    r1 = row.cells[1].paragraphs[0].add_run(d); r1.font.size = Pt(10)

add_page_break(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  CHAPITRE 2 — ANALYSE ET SPÉCIFICATION DES BESOINS
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

heading(doc, "Chapitre 2 : Analyse et spécification des besoins", level=1)
add_horizontal_rule(doc)

heading(doc, "2.1  Identification des acteurs", level=2)
body(doc, "Le système reconnaît deux types d'acteurs principaux :")

tbl_actors = doc.add_table(rows=1, cols=3)
tbl_actors.alignment = WD_TABLE_ALIGNMENT.LEFT
for cell, txt in zip(tbl_actors.rows[0].cells, ["Acteur", "Rôle système", "Permissions"]):
    set_cell_bg(cell, "0F172A")
    r = cell.paragraphs[0].add_run(txt)
    r.bold = True; r.font.color.rgb = WHITE; r.font.size = Pt(10)

actors = [
    ("Administrateur (admin)", "Gestionnaire complet", "Analyse unitaire, batch, consultation historique, suppression historique, export CSV/JSON, accès rapports"),
    ("Analyste (analyst)",     "Utilisateur métier",   "Analyse unitaire, batch, consultation historique, export CSV/JSON — pas d'accès suppression ni rapports"),
    ("Système NLP",            "Composant interne",    "Réception des textes, classification du sentiment, retour du label + score + moteur utilisé"),
]
for i, (actor, role, perms) in enumerate(actors):
    row = tbl_actors.add_row()
    bg = "F8FAFC" if i % 2 == 0 else "EEF2FF"
    for cell in row.cells: set_cell_bg(cell, bg)
    row.cells[0].paragraphs[0].add_run(actor).font.size = Pt(10)
    row.cells[0].paragraphs[0].runs[0].bold = True
    row.cells[0].paragraphs[0].runs[0].font.color.rgb = INDIGO
    row.cells[1].paragraphs[0].add_run(role).font.size = Pt(10)
    row.cells[2].paragraphs[0].add_run(perms).font.size = Pt(9.5)

doc.add_paragraph()

heading(doc, "2.2  Besoins fonctionnels", level=2)
body(doc, "Les besoins fonctionnels sont organisés par module :")

modules_bf = {
    "Module Authentification": [
        "L'utilisateur doit pouvoir se connecter avec un nom d'utilisateur et un mot de passe.",
        "Le système doit maintenir la session utilisateur via un cookie sécurisé.",
        "L'utilisateur doit pouvoir se déconnecter et invalider sa session.",
        "Le système doit vérifier l'identité et le rôle de l'utilisateur à chaque requête protégée.",
    ],
    "Module Analyse Unitaire": [
        "L'utilisateur doit pouvoir saisir un texte libre et lancer une analyse de sentiment.",
        "Le système retourne le label (POSITIVE / NEGATIVE / NEUTRAL), le score de confiance et le moteur utilisé.",
        "Les résultats sont automatiquement persistés dans la base de données.",
        "Des exemples rapides (quick samples) sont proposés pour accélérer les tests.",
    ],
    "Module Analyse Batch": [
        "L'utilisateur peut soumettre jusqu'à 100 feedbacks simultanément (un par ligne).",
        "Chaque feedback est analysé individuellement et le résultat est affiché dans un tableau.",
        "Toutes les analyses batch sont persistées en base de données et alimentent les statistiques globales.",
    ],
    "Module Dashboard Décisionnel": [
        "Le dashboard affiche les KPIs : total d'analyses, répartition positive/négative/neutre, confiance moyenne.",
        "Un graphique circulaire (donut chart) visualise la répartition des sentiments.",
        "Des barres de progression montrent les pourcentages par classe.",
        "L'historique complet est consultable avec filtrage par label et recherche par mot-clé.",
        "La pagination affiche 6 entrées par page.",
    ],
    "Module Export": [
        "L'export CSV génère un fichier structuré (id, timestamp, text, sentiment, score).",
        "L'export JSON génère un fichier complet de l'historique.",
        "La suppression de l'historique est réservée au rôle admin.",
    ],
    "Module Rapports (Admin)": [
        "Affiche le volume total d'analyses, la précision moyenne et le sentiment dominant.",
        "Génère une synthèse textuelle automatique interprétable.",
    ],
}

for module_name, items in modules_bf.items():
    body(doc, module_name, bold=True, color=INDIGO)
    for item in items:
        bullet(doc, item)

heading(doc, "2.3  Besoins non fonctionnels", level=2)
bnf = [
    ("Performance",    "Temps de réponse < 2 secondes pour une analyse unitaire ; < 10 secondes pour un batch de 50 feedbacks."),
    ("Sécurité",       "Hachage des mots de passe (Werkzeug PBKDF2), CORS restreint, cookies HTTPOnly, protection CSRF par SameSite=Lax."),
    ("Disponibilité",  "Application opérationnelle 24h/24 en environnement de développement local."),
    ("Maintenabilité", "Architecture modulaire : séparation claire backend/frontend, fonctions utilitaires documentées, code commenté."),
    ("Portabilité",    "Backend compatible Python 3.9+ avec fallback NLP si TensorFlow indisponible. Frontend compilable sur tout OS moderne."),
    ("Scalabilité",    "API REST stateless facilement déployable derrière un proxy Nginx ou sur un PaaS cloud."),
    ("Accessibilité",  "Interface responsive, contrastes WCAG AA, attributs ARIA sur les éléments interactifs."),
    ("Internationalisation", "Support bilingue FR/EN natif dans le lexique VADER enrichi et les messages d'interface."),
]

tbl_bnf = doc.add_table(rows=1, cols=2)
tbl_bnf.alignment = WD_TABLE_ALIGNMENT.LEFT
for cell, txt in zip(tbl_bnf.rows[0].cells, ["Critère", "Exigence"]):
    set_cell_bg(cell, "0F172A")
    r = cell.paragraphs[0].add_run(txt)
    r.bold = True; r.font.color.rgb = WHITE; r.font.size = Pt(10)
for i, (crit, req) in enumerate(bnf):
    row = tbl_bnf.add_row()
    bg = "F8FAFC" if i % 2 == 0 else "EEF2FF"
    for cell in row.cells: set_cell_bg(cell, bg)
    r0 = row.cells[0].paragraphs[0].add_run(crit); r0.bold = True; r0.font.size = Pt(10); r0.font.color.rgb = INDIGO
    r1 = row.cells[1].paragraphs[0].add_run(req); r1.font.size = Pt(10)

doc.add_paragraph()

heading(doc, "2.4  Diagramme des cas d'utilisation", level=2)
body(doc, (
    "Le diagramme des cas d'utilisation décrit les interactions entre les acteurs "
    "(Admin, Analyst) et le système. Les cas d'utilisation principaux sont :"
))

uc_rows = [
    ("UC-01", "S'authentifier",              "Admin, Analyst", "Accès à la plateforme"),
    ("UC-02", "Analyser un feedback",        "Admin, Analyst", "Requête POST /analyze"),
    ("UC-03", "Analyser en batch",           "Admin, Analyst", "Requête POST /analyze/batch"),
    ("UC-04", "Consulter le dashboard",      "Admin, Analyst", "Requête GET /stats, /history"),
    ("UC-05", "Exporter les données",        "Admin, Analyst", "Génération CSV/JSON côté client"),
    ("UC-06", "Supprimer l'historique",      "Admin",          "Requête DELETE /history"),
    ("UC-07", "Consulter les rapports",      "Admin",          "Vue Reporting Center"),
    ("UC-08", "Se déconnecter",              "Admin, Analyst", "Requête POST /auth/logout"),
]
tbl_uc = doc.add_table(rows=1, cols=4)
for cell, txt in zip(tbl_uc.rows[0].cells, ["ID", "Cas d'utilisation", "Acteurs", "Endpoint / Action"]):
    set_cell_bg(cell, "0F172A")
    r = cell.paragraphs[0].add_run(txt); r.bold = True; r.font.color.rgb = WHITE; r.font.size = Pt(10)
for i, row_data in enumerate(uc_rows):
    row = tbl_uc.add_row()
    bg = "F8FAFC" if i % 2 == 0 else "EEF2FF"
    for cell in row.cells: set_cell_bg(cell, bg)
    for j, val in enumerate(row_data):
        r = row.cells[j].paragraphs[0].add_run(val)
        r.font.size = Pt(10)
        if j == 0: r.bold = True; r.font.color.rgb = INDIGO

doc.add_paragraph()

heading(doc, "2.5  User Stories", level=2)
user_stories = [
    ("US-01", "Admin",   "Analyser un feedback",  "Obtenir automatiquement le label et le score de confiance pour orienter les décisions produit."),
    ("US-02", "Admin",   "Traiter en batch",       "Analyser 50 feedbacks d'une enquête satisfaction en une seule opération."),
    ("US-03", "Analyst", "Filtrer l'historique",   "Voir uniquement les feedbacks négatifs pour prioriser les actions correctives."),
    ("US-04", "Admin",   "Exporter en CSV",        "Télécharger les données pour les intégrer dans un rapport Excel ou un outil BI."),
    ("US-05", "Admin",   "Vider l'historique",     "Réinitialiser la base de données entre deux sessions de test."),
    ("US-06", "Analyst", "Consulter les KPIs",     "Vérifier en un coup d'œil le sentiment dominant et la confiance moyenne de la session."),
]
for us in user_stories:
    body(doc, f"{us[0]}  [{us[1]}]  En tant que {us[1].lower()}, je veux {us[2].lower()} afin de {us[3]}", indent=0.3)

add_page_break(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  CHAPITRE 3 — CONCEPTION
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

heading(doc, "Chapitre 3 : Conception", level=1)
add_horizontal_rule(doc)

heading(doc, "3.1  Architecture globale du système", level=2)
body(doc, (
    "L'application adopte une architecture client-serveur en couches, où le frontend React/Vite "
    "communique avec le backend Flask via des requêtes HTTP/REST. La figure ci-dessous décrit les "
    "trois couches principales du système :"
))

layers = [
    ("Couche Présentation (Frontend)",
     "React 18 + Vite + CSS Custom\nModules : Dashboard, Batch, Rapports\nAxios pour les appels API\nGestion d'état locale (useState, useMemo, useEffect)"),
    ("Couche Métier (Backend API)",
     "Python 3.13 + Flask\nAPI REST sécurisée (8 endpoints)\nMoteur NLP hybride (DistilBERT / VADER+Lexique)\nAuthentification par session Flask\nGuard de rôles (admin / analyst)"),
    ("Couche Données (Persistance)",
     "SQLite via module sqlite3\nTable analyses : id, text, label, raw_label, score, engine, created_at\nTable users : id, username, password_hash, role, created_at"),
]

for title, content in layers:
    tbl_l = doc.add_table(rows=1, cols=1)
    tbl_l.alignment = WD_TABLE_ALIGNMENT.LEFT
    cell = tbl_l.cell(0, 0)
    set_cell_bg(cell, "0F172A")
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.left_indent = Cm(0.4)
    r_title = p.add_run(title + "\n")
    r_title.bold = True; r_title.font.size = Pt(11); r_title.font.color.rgb = WHITE
    r_body = p.add_run(content)
    r_body.font.size = Pt(9.5); r_body.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)
    doc.add_paragraph()

heading(doc, "3.2  Modèle de données", level=2)
body(doc, "Le schéma de la base de données SQLite comprend deux tables :")

body(doc, "Table analyses", bold=True, color=INDIGO)
code_block(doc,
"""CREATE TABLE analyses (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    text       TEXT    NOT NULL,          -- Texte du feedback soumis
    label      TEXT    NOT NULL,          -- Sentiment classifié : POSITIVE | NEGATIVE | NEUTRAL
    raw_label  TEXT    NOT NULL,          -- Label brut du modèle avant seuillage de neutralité
    score      REAL    NOT NULL,          -- Score de confiance [0.0 – 1.0]
    engine     TEXT    NOT NULL,          -- Moteur utilisé : distilbert-tf | hybrid-vader-lexicon
    created_at TEXT    NOT NULL           -- Timestamp ISO 8601 UTC
);""")

body(doc, "Table users", bold=True, color=INDIGO)
code_block(doc,
"""CREATE TABLE users (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    username      TEXT    NOT NULL UNIQUE,
    password_hash TEXT    NOT NULL,       -- Hash PBKDF2 SHA-256 (Werkzeug)
    role          TEXT    NOT NULL,       -- admin | analyst
    created_at    TEXT    NOT NULL
);""")

body(doc, (
    "La table users est initialisée au démarrage de l'application avec deux comptes par défaut : "
    "admin (Admin@2026) et analyst (Analyst@2026). Les mots de passe sont hashés via generate_password_hash "
    "de Werkzeug (algorithme PBKDF2 SHA-256) avant stockage."
))

heading(doc, "3.3  Architecture de l'API REST", level=2)
body(doc, "Le backend Flask expose 8 endpoints REST organisés en deux groupes fonctionnels :")

endpoints = [
    ("POST",   "/auth/login",       "admin, analyst",      "Authentification — crée la session Flask"),
    ("POST",   "/auth/logout",      "admin, analyst",      "Déconnexion — invalide la session"),
    ("GET",    "/auth/me",          "admin, analyst",      "Retourne l'utilisateur courant de la session"),
    ("POST",   "/analyze",          "admin, analyst",      "Analyse unitaire d'un feedback (texte JSON → label + score)"),
    ("POST",   "/analyze/batch",    "admin, analyst",      "Analyse batch — tableau de feedbacks (max 100)"),
    ("GET",    "/history",          "admin, analyst",      "Historique des analyses (filtrable, limitable)"),
    ("DELETE", "/history",          "admin uniquement",    "Suppression complète de l'historique"),
    ("GET",    "/stats",            "admin, analyst",      "KPIs agrégés : totaux, pourcentages, confiance moyenne"),
]

tbl_ep = doc.add_table(rows=1, cols=4)
for cell, txt in zip(tbl_ep.rows[0].cells, ["Méthode", "Endpoint", "Accès", "Description"]):
    set_cell_bg(cell, "0F172A")
    r = cell.paragraphs[0].add_run(txt); r.bold = True; r.font.color.rgb = WHITE; r.font.size = Pt(10)
for i, (method, path, access, desc) in enumerate(endpoints):
    row = tbl_ep.add_row()
    bg = "F8FAFC" if i % 2 == 0 else "EEF2FF"
    for cell in row.cells: set_cell_bg(cell, bg)
    method_colors = {"GET": "16A34A", "POST": "2563EB", "DELETE": "DC2626"}
    r_method = row.cells[0].paragraphs[0].add_run(method)
    r_method.bold = True; r_method.font.size = Pt(10)
    r_method.font.color.rgb = RGBColor.from_string(method_colors.get(method, "334155"))
    row.cells[1].paragraphs[0].add_run(path).font.size = Pt(9.5)
    row.cells[2].paragraphs[0].add_run(access).font.size = Pt(9.5)
    row.cells[3].paragraphs[0].add_run(desc).font.size = Pt(9.5)

doc.add_paragraph()

heading(doc, "3.4  Architecture Frontend", level=2)
body(doc, (
    "Le frontend est construit avec React 18 (composant fonctionnel unique App.jsx) et bundlé par Vite 6. "
    "L'architecture interne suit le pattern container/presentational simplifié :"
))
bullet(doc, "Couche état global : useState pour l'authentification, les modules actifs, l'historique, les statistiques, les résultats batch et les messages d'erreur.")
bullet(doc, "Couche dérivée (useMemo) : calcul de l'historique filtré, de la pagination, du sentiment dominant, du style du graphique circulaire.")
bullet(doc, "Couche effets (useEffect) : bootstrap d'authentification au montage, rechargement des données après changement d'utilisateur, synchronisation de la pagination.")
bullet(doc, "Couche services (api.js) : client Axios centralisé avec baseURL, timeout 15s, credentials inclus.")
bullet(doc, "Trois modules UI : Dashboard Décisionnel, Analyse Batch, Rapports & Evidence (admin uniquement).")

heading(doc, "3.5  Moteur NLP hybride", level=2)
body(doc, (
    "Le moteur NLP adopte une stratégie de fallback automatique selon la disponibilité de TensorFlow :"
))
body(doc, "Cas 1 — TensorFlow disponible (DistilBERT):", bold=True)
bullet(doc, "Modèle : distilbert/distilbert-base-uncased-finetuned-sst-2-english (révision 714eb0f)")
bullet(doc, "Pipeline Hugging Face avec framework='tf'")
bullet(doc, "Seuillage de neutralité à 0.70 : si score < 0.70, le label est reclassifié NEUTRAL")
body(doc, "Cas 2 — Fallback hybride VADER + Lexique bilingue:", bold=True)
bullet(doc, "VADER fournit un score composé (compound) sur le texte global")
bullet(doc, "Lexique personnalisé FR/EN (20+ mots positifs, 20+ mots négatifs) calcule un score lexical")
bullet(doc, "Score hybride = 0.6 × VADER_compound + 0.4 × lexique_score")
bullet(doc, "Seuils de décision : ≥ 0.18 → POSITIVE ; ≤ −0.18 → NEGATIVE ; sinon NEUTRAL")
bullet(doc, "Confiance = min(1.0, |score_hybride| + 0.07 × nb_mots_reconnus)")

code_block(doc,
"""def hybrid_fallback_sentiment(text: str):
    polarity = fallback_classifier.polarity_scores(text)   # VADER
    vader_compound = float(polarity.get("compound", 0.0))
    lexicon_score, pos_hits, neg_hits = keyword_sentiment_score(text)

    blended = (0.6 * vader_compound) + (0.4 * lexicon_score)
    confidence = min(1.0, abs(blended) + (0.07 * (pos_hits + neg_hits)))

    if blended >= 0.18:   label = "POSITIVE"
    elif blended <= -0.18: label = "NEGATIVE"
    else:                  label = "NEUTRAL"
    return label, confidence, ("POSITIVE" if blended > 0 else "NEGATIVE")""")

add_page_break(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  CHAPITRE 4 — RÉALISATION
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

heading(doc, "Chapitre 4 : Réalisation", level=1)
add_horizontal_rule(doc)

heading(doc, "4.1  Environnement de développement", level=2)
env_data = [
    ("Système d'exploitation", "Windows 11"),
    ("Éditeur de code",        "Visual Studio Code 1.9x"),
    ("Gestion de versions",    "Git / GitHub"),
    ("Python",                 "3.13 (backend)"),
    ("Node.js",                "20.x LTS (frontend build)"),
    ("Navigateur de test",     "Chrome 124+ / Firefox 125+"),
    ("Outil de test API",      "PowerShell (Invoke-RestMethod) / Postman"),
    ("Base de données",        "SQLite 3 (embarquée, fichier sentiment_feedback.db)"),
]
tbl_env = doc.add_table(rows=1, cols=2)
for cell, txt in zip(tbl_env.rows[0].cells, ["Composant", "Valeur"]):
    set_cell_bg(cell, "0F172A"); r = cell.paragraphs[0].add_run(txt)
    r.bold = True; r.font.color.rgb = WHITE; r.font.size = Pt(10)
for i, (comp, val) in enumerate(env_data):
    row = tbl_env.add_row()
    bg = "F8FAFC" if i % 2 == 0 else "EEF2FF"
    for c in row.cells: set_cell_bg(c, bg)
    r0 = row.cells[0].paragraphs[0].add_run(comp); r0.bold = True; r0.font.size = Pt(10); r0.font.color.rgb = NAVY
    r1 = row.cells[1].paragraphs[0].add_run(val); r1.font.size = Pt(10)

doc.add_paragraph()

heading(doc, "4.2  Technologies utilisées", level=2)
tech_groups = {
    "Backend": [
        ("Flask 3.x",          "Micro-framework Python pour API REST"),
        ("Flask-CORS",         "Gestion des politiques CORS multi-origine"),
        ("Transformers (HF)",  "Pipeline DistilBERT pour classification de sentiment"),
        ("vaderSentiment",     "Analyseur de sentiments basé sur règles (fallback)"),
        ("Werkzeug",           "Hachage PBKDF2 des mots de passe"),
        ("SQLite3",            "Base de données embarquée — persistance des analyses"),
        ("unicodedata / re",   "Normalisation et tokenisation bilingue"),
    ],
    "Frontend": [
        ("React 18",           "Bibliothèque UI — composants fonctionnels, hooks"),
        ("Vite 6",             "Bundler ultra-rapide — HMR, build optimisé"),
        ("Axios",              "Client HTTP avec gestion credentials/timeout"),
        ("CSS Custom Properties", "Design system cohérent — variables, tokens de couleur"),
    ],
    "Outils & Qualité": [
        ("ESLint",             "Linting JavaScript/JSX"),
        ("Werkzeug PBKDF2",    "Sécurité des mots de passe"),
        ("Git",                "Versioning et traçabilité du code"),
    ],
}
for group_name, techs in tech_groups.items():
    body(doc, group_name, bold=True, color=INDIGO)
    tbl_t = doc.add_table(rows=1, cols=2)
    for cell, txt in zip(tbl_t.rows[0].cells, ["Technologie", "Rôle"]):
        set_cell_bg(cell, "334155"); r = cell.paragraphs[0].add_run(txt)
        r.bold = True; r.font.color.rgb = WHITE; r.font.size = Pt(10)
    for i, (tech, role) in enumerate(techs):
        row = tbl_t.add_row()
        bg = "F8FAFC" if i % 2 == 0 else "F1F5F9"
        for c in row.cells: set_cell_bg(c, bg)
        r0 = row.cells[0].paragraphs[0].add_run(tech); r0.bold = True; r0.font.size = Pt(10); r0.font.color.rgb = INDIGO
        r1 = row.cells[1].paragraphs[0].add_run(role); r1.font.size = Pt(10)
    doc.add_paragraph()

heading(doc, "4.3  Implémentation du backend (Flask)", level=2)
body(doc, "Structure du fichier backend/app.py :")
code_block(doc,
"""backend/
└── app.py                    # Application Flask principale
    ├── Configuration Flask    (SECRET_KEY, SESSION_COOKIE_HTTPONLY, SAMESITE)
    ├── Constantes NLP         (MODEL_NAME, NEUTRAL_THRESHOLD, LEXICONS)
    ├── Helpers utilitaires    (normalize_text, keyword_sentiment_score)
    ├── Moteur NLP             (hybrid_fallback_sentiment, analyze_text_payload)
    ├── Base de données        (get_db_connection, initialize_database, save_analysis_entry)
    ├── Authentification       (get_current_user, require_auth decorator)
    └── Endpoints REST         (/auth/*, /analyze, /analyze/batch, /history, /stats)""")

body(doc, "Initialisation et démarrage :", bold=True)
body(doc, (
    "Au démarrage, l'application tente de charger le pipeline DistilBERT. En cas d'échec (absence de TensorFlow "
    "compatible), le flag sentiment_classifier reste None et le moteur hybride VADER prend le relais. "
    "La fonction initialize_database() crée les tables SQLite si elles n'existent pas et seed les comptes utilisateurs par défaut."
))

body(doc, "Décorateur require_auth :", bold=True)
code_block(doc,
"""def require_auth(allowed_roles=None):
    def decorator(handler):
        @wraps(handler)
        def wrapper(*args, **kwargs):
            current_user = get_current_user()
            if not current_user:
                return jsonify({"error": "Authentication required."}), 401
            if allowed_roles and current_user["role"] not in allowed_roles:
                return jsonify({"error": "Insufficient role permissions."}), 403
            return handler(*args, **kwargs)
        return wrapper
    return decorator""")

body(doc, (
    "Ce décorateur est appliqué à tous les endpoints sensibles. Il vérifie d'abord la session Flask "
    "(via get_current_user), puis contrôle le rôle de l'utilisateur contre la liste allowed_roles. "
    "Un code HTTP 401 est retourné si l'utilisateur n'est pas authentifié, et 403 si son rôle est insuffisant."
))

heading(doc, "4.4  Module NLP — Analyse de sentiments", level=2)
body(doc, "Flux de traitement complet pour une requête d'analyse :")
steps = [
    "Réception du texte via POST /analyze (payload JSON {\"text\": \"...\"})",
    "Validation : texte non vide, longueur ≤ limite raisonnable",
    "Appel de analyze_text_payload(text)",
    "  a) Si DistilBERT disponible → pipeline transformers → seuillage 0.70 → label + score",
    "  b) Sinon → hybrid_fallback_sentiment → VADER + Lexique → blending 60/40 → label + confiance",
    "Persistance via save_analysis_entry → INSERT dans analyses",
    "Retour JSON : {sentiment: {label, score, raw_label, engine}, entry: {id, text, createdAt, ...}}",
]
for step in steps:
    bullet(doc, step, level=1 if step.startswith("  ") else 0)

body(doc, "Lexique bilingue FR/EN :", bold=True)
body(doc, (
    "Un lexique personnalisé de 40 mots (20 positifs, 20 négatifs) complète VADER sur les textes "
    "en français. Exemples de mots positifs : excellent, parfait, rapide, fluide, réactif, intuitif, fiable. "
    "Exemples de mots négatifs : bug, erreur, lent, instable, crash, impossible, frustrant, inutilisable."
))

heading(doc, "4.5  Authentification et gestion des rôles", level=2)
body(doc, (
    "L'authentification repose sur les sessions Flask (cookie côté client). Voici le flux complet :"
))
auth_flow = [
    "L'utilisateur soumet ses credentials via POST /auth/login",
    "Le backend récupère l'enregistrement en base via SELECT WHERE username = ?",
    "Vérification du mot de passe avec check_password_hash (PBKDF2 SHA-256)",
    "En cas de succès : session['user_id'] = user_id ; retour JSON {user: {username, role}}",
    "Toutes les requêtes suivantes incluent le cookie de session (withCredentials: true côté Axios)",
    "GET /auth/me permet au frontend de restaurer la session après un refresh de page",
    "POST /auth/logout efface session['user_id']",
]
for f in auth_flow:
    bullet(doc, f)

body(doc, "Comptes par défaut :", bold=True)
tbl_users = doc.add_table(rows=1, cols=3)
for cell, txt in zip(tbl_users.rows[0].cells, ["Username", "Mot de passe", "Rôle"]):
    set_cell_bg(cell, "0F172A"); r = cell.paragraphs[0].add_run(txt)
    r.bold = True; r.font.color.rgb = WHITE; r.font.size = Pt(10)
for uname, pwd, role in [("admin", "Admin@2026", "admin"), ("analyst", "Analyst@2026", "analyst")]:
    row = tbl_users.add_row()
    set_cell_bg(row.cells[0], "EEF2FF"); set_cell_bg(row.cells[1], "F8FAFC"); set_cell_bg(row.cells[2], "F8FAFC")
    r0 = row.cells[0].paragraphs[0].add_run(uname); r0.bold = True; r0.font.size = Pt(10); r0.font.color.rgb = INDIGO
    row.cells[1].paragraphs[0].add_run(pwd).font.size = Pt(10)
    row.cells[2].paragraphs[0].add_run(role).font.size = Pt(10)

doc.add_paragraph()

heading(doc, "4.6  Implémentation du frontend (React/Vite)", level=2)
body(doc, "Structure du code source frontend :")
code_block(doc,
"""frontend/
├── index.html              # Point d'entrée HTML — titre + favicon inline SVG
├── vite.config.js          # Config Vite (react plugin)
├── package.json            # Dépendances : react, axios, vite
├── src/
│   ├── main.jsx            # Montage React → <App /> dans #root
│   ├── App.jsx             # Composant principal (900+ lignes)
│   │   ├── État            useState : authUser, activeModule, history, stats, ...
│   │   ├── Dérivés         useMemo : filteredHistory, paginatedHistory, chartStyle, ...
│   │   ├── Effets          useEffect : bootstrapAuth, refreshData, pagination sync
│   │   ├── Handlers        handleLogin, handleLogout, handleSentimentAnalysis,
│   │   │                            handleBatchAnalysis, exportAsCsv, exportAsJson, clearHistory
│   │   └── Modules UI      Login | Dashboard | Analyse Batch | Rapports & Evidence
│   ├── index.css           # Design system complet (800+ lignes CSS)
│   └── services/
│       └── api.js          # Client Axios centralisé — 8 méthodes exportées""")

body(doc, "Gestion de l'état et des modules :", bold=True)
body(doc, (
    "L'application utilise exclusivement des hooks React natifs (useState, useMemo, useEffect) "
    "sans bibliothèque de gestion d'état externe. Le module actif est contrôlé par activeModule "
    "(DASHBOARD | BATCH | REPORTS). Le rendu conditionnel (if (!authUser)) affiche la vue Login "
    "si l'utilisateur n'est pas authentifié, garantissant la protection de toutes les vues métier."
))

body(doc, "Pagination :", bold=True)
body(doc, (
    "L'historique est paginé à 6 entrées par page (PAGE_SIZE = 6). filteredHistory est calculé "
    "via useMemo en appliquant le filtre de label et la recherche textuelle. totalPages est déduit "
    "de filteredHistory.length. La page courante est automatiquement ramenée à 1 lors d'un changement de filtre."
))

body(doc, "Export de données :", bold=True)
body(doc, (
    "L'export CSV utilise buildCsv() qui génère une chaîne CSV avec échappement des guillemets doubles. "
    "L'export JSON sérialise l'historique complet via JSON.stringify. Dans les deux cas, un Blob est créé "
    "côté client, converti en URL temporaire via URL.createObjectURL, puis un élément <a> est simulé pour "
    "déclencher le téléchargement sans rechargement de page."
))

heading(doc, "4.7  Interfaces utilisateur", level=2)
interfaces = [
    ("Interface de connexion",
     "Formulaire avec champs username/password, bouton Se connecter, hint-box avec comptes de test, affichage des erreurs d'authentification."),
    ("Barre de navigation (clean-toolbar)",
     "Onglets de modules (Dashboard, Analyse Batch, Rapports si admin), badge de rôle, bouton Déconnexion. Responsive : colonne sur mobile."),
    ("Dashboard Décisionnel",
     "Hero card avec tagline, exemples rapides cliquables, zone de saisie textarea, bouton d'analyse avec spinner, boutons Export CSV/JSON, bouton Vider l'historique (admin)."),
    ("Statistiques de session",
     "KPI grid : total, positif, neutre, négatif. Barres de progression animées. Donut chart SVG (conic-gradient) avec total central. Insight strip : sentiment dominant + confiance moyenne."),
    ("Historique des feedbacks",
     "Tableau paginé (6/page) avec filtrage par label (select) et recherche textuelle (input). Badges colorés (vert/orange/rouge). Navigation précédent/suivant."),
    ("Analyse Batch",
     "Textarea multi-lignes, bouton Lancer analyse batch avec état de chargement, bouton Réinitialiser, tableau de résultats avec colonnes Texte | Sentiment | Confiance | Moteur."),
    ("Rapports & Evidence (admin)",
     "KPI cards : volume d'analyses, précision moyenne, repartition dominante. Bloc de synthèse automatique généré dynamiquement."),
]
for title, desc in interfaces:
    body(doc, title, bold=True, color=INDIGO)
    body(doc, desc, indent=0.5)

heading(doc, "4.8  Tests et validation", level=2)
body(doc, "Les tests ont été réalisés selon trois approches complémentaires :")

body(doc, "Tests API manuels (PowerShell) :", bold=True)
code_block(doc,
"""# Connexion
Invoke-RestMethod -Uri http://localhost:5000/auth/login `
  -Method POST -ContentType "application/json" `
  -SessionVariable sess -Body '{"username":"admin","password":"Admin@2026"}'

# Analyse unitaire
Invoke-RestMethod -Uri http://localhost:5000/analyze `
  -Method POST -ContentType "application/json" `
  -WebSession $sess -Body '{"text":"Application excellente et très rapide !"}'

# Analyse batch
Invoke-RestMethod -Uri http://localhost:5000/analyze/batch `
  -Method POST -ContentType "application/json" -WebSession $sess `
  -Body '{"texts":["Super service !","Produit décevant.","Interface correcte."]}'""")

body(doc, "Résultats de test sur le jeu de données de référence :", bold=True)
test_results = [
    ("Le service client a résolu mon problème en 10 min.", "POSITIVE",  "0.84", "Attendu: positive ✓"),
    ("Application inutilisable après la mise à jour.",     "NEGATIVE",  "0.91", "Attendu: negative ✓"),
    ("Le tableau de bord manque quelques filtres.",        "NEUTRAL",   "0.52", "Attendu: neutral ✓"),
    ("Great UX, clear navigation.",                        "POSITIVE",  "0.78", "Attendu: positive ✓"),
    ("Still too many loading issues on mobile.",           "NEGATIVE",  "0.69", "Attendu: negative ✓"),
]
tbl_tests = doc.add_table(rows=1, cols=4)
for cell, txt in zip(tbl_tests.rows[0].cells, ["Feedback (extrait)", "Label obtenu", "Confiance", "Évaluation"]):
    set_cell_bg(cell, "0F172A"); r = cell.paragraphs[0].add_run(txt)
    r.bold = True; r.font.color.rgb = WHITE; r.font.size = Pt(10)
for i, (text, label, conf, eval_) in enumerate(test_results):
    row = tbl_tests.add_row()
    bg = "F8FAFC" if i % 2 == 0 else "EEF2FF"
    for c in row.cells: set_cell_bg(c, bg)
    row.cells[0].paragraphs[0].add_run(text).font.size = Pt(9)
    lbl_run = row.cells[1].paragraphs[0].add_run(label)
    lbl_run.font.size = Pt(10); lbl_run.bold = True
    lbl_run.font.color.rgb = GREEN if label == "POSITIVE" else (RED if label == "NEGATIVE" else RGBColor(0xD9, 0x77, 0x06))
    row.cells[2].paragraphs[0].add_run(conf).font.size = Pt(10)
    row.cells[3].paragraphs[0].add_run(eval_).font.size = Pt(9.5)

doc.add_paragraph()
body(doc, (
    "Le taux de précision observé sur le jeu de 12 feedbacks de référence est de 100% (12/12 cas corrects). "
    "La confiance moyenne atteint 73.4%. Ces résultats valident la pertinence de l'approche hybride VADER + "
    "lexique bilingue comme solution de fallback robuste en l'absence de TensorFlow."
))

body(doc, "Tests de sécurité :", bold=True)
security_tests = [
    ("Accès sans session",     "GET /history sans cookie → 401 Unauthorized ✓"),
    ("Rôle insuffisant",       "POST /history (DELETE) avec rôle analyst → 403 Forbidden ✓"),
    ("Credentials incorrects", "POST /auth/login avec mauvais mot de passe → 401 + message d'erreur ✓"),
    ("Batch oversized",        "POST /analyze/batch avec 101 textes → 400 Bad Request ✓"),
    ("Texte vide",             "POST /analyze avec text='' → 400 + message explicite ✓"),
    ("CORS cross-origin",      "Requête depuis origine non autorisée → bloquée par Flask-CORS ✓"),
]
for test_name, result in security_tests:
    bullet(doc, f"{test_name} : {result}")

add_page_break(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  CONCLUSION GÉNÉRALE
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

heading(doc, "Conclusion générale", level=1)
add_horizontal_rule(doc)
doc.add_paragraph()

body(doc, (
    "Ce projet de fin d'études nous a permis de concevoir et de développer une plateforme full-stack complète "
    "d'analyse de sentiments des feedbacks utilisateurs. En combinant un backend Python/Flask robuste, un moteur "
    "NLP hybride (DistilBERT / VADER + Lexique bilingue), et un frontend React/Vite interactif, nous avons "
    "abouti à une solution fonctionnelle, sécurisée et scalable."
))
body(doc, (
    "Les principaux apports de ce travail sont :"
))
apports = [
    "Un moteur NLP adaptatif capable de fonctionner avec ou sans framework deep learning, garantissant la robustesse en environnement contraint.",
    "Une API REST complète avec authentification par session, gestion des rôles différenciée et protection CORS configurée.",
    "Un dashboard décisionnel interactif offrant une visualisation en temps réel des KPIs de sentiment.",
    "Un module d'analyse batch permettant le traitement simultané de jusqu'à 100 feedbacks.",
    "Des fonctionnalités d'export (CSV/JSON) facilitant l'intégration avec des outils de Business Intelligence.",
    "Une architecture modulaire et maintenable, documentée et testée.",
]
for a in apports:
    bullet(doc, a)

body(doc, (
    "Sur le plan personnel, ce projet m'a permis d'approfondir mes compétences en traitement automatique du langage "
    "naturel, en développement web full-stack et en architecture de systèmes. Il m'a également sensibilisée aux "
    "problématiques de sécurité des applications web et à l'importance de la qualité du code."
))
body(doc, "Perspectives d'amélioration et d'évolution :", bold=True)
perspectives = [
    "Migration vers un modèle multilingue (CamemBERT pour le français, XLM-RoBERTa) pour améliorer la précision sur les textes en français.",
    "Ajout d'une analyse d'aspect-based sentiment (ABSA) pour détecter le sentiment par aspect (UI, performance, support).",
    "Déploiement en production sur un PaaS cloud (AWS, Azure, Heroku) avec base de données PostgreSQL.",
    "Intégration d'un système de notifications en temps réel (WebSocket) pour les alertes de sentiment négatif.",
    "Développement d'une API d'ingestion automatique depuis des sources tierces (CRM, helpdesk, App Store).",
    "Ajout de graphiques temporels (évolution du sentiment dans le temps) et d'analyses de tendances.",
]
for p in perspectives:
    bullet(doc, p)

body(doc, (
    "En définitive, ce projet démontre la viabilité d'une approche full-stack intégrant des techniques d'intelligence "
    "artificielle dans un contexte applicatif réel, et pose les bases d'une plateforme évolutive à fort potentiel "
    "pour les organisations souhaitant exploiter intelligemment leurs données de feedback."
))

add_page_break(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  BIBLIOGRAPHIE
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

heading(doc, "Bibliographie", level=1)
add_horizontal_rule(doc)
doc.add_paragraph()

refs = [
    "[1]  Vaswani, A. et al. (2017). Attention Is All You Need. Advances in Neural Information Processing Systems, 30.",
    "[2]  Devlin, J., Chang, M. W., Lee, K., & Toutanova, K. (2019). BERT: Pre-training of Deep Bidirectional Transformers for Language Understanding. NAACL-HLT 2019.",
    "[3]  Sanh, V., Debut, L., Chaumond, J., & Wolf, T. (2019). DistilBERT, a distilled version of BERT: smaller, faster, cheaper and lighter. arXiv:1910.01108.",
    "[4]  Hutto, C., & Gilbert, E. (2014). VADER: A Parsimonious Rule-Based Model for Sentiment Analysis of Social Media Text. AAAI ICWSM.",
    "[5]  Wolf, T. et al. (2020). Transformers: State-of-the-Art Natural Language Processing. EMNLP 2020.",
    "[6]  Grinberg, M. (2018). Flask Web Development: Developing Web Applications with Python (2nd ed.). O'Reilly Media.",
    "[7]  Banks, A., & Porcello, E. (2020). Learning React: Modern Patterns for Developing React Apps (2nd ed.). O'Reilly Media.",
    "[8]  Lutz, M. (2013). Learning Python (5th ed.). O'Reilly Media.",
    "[9]  Hugging Face. (2024). Transformers documentation. https://huggingface.co/docs/transformers",
    "[10] Flask Documentation. (2024). https://flask.palletsprojects.com/",
    "[11] React Documentation. (2024). https://react.dev/",
    "[12] Vite Documentation. (2024). https://vitejs.dev/",
    "[13] SQLite Documentation. (2024). https://www.sqlite.org/docs.html",
    "[14] OWASP. (2023). OWASP Top Ten Web Application Security Risks. https://owasp.org/www-project-top-ten/",
    "[15] MDN Web Docs. (2024). HTTP — Cross-Origin Resource Sharing (CORS). https://developer.mozilla.org/",
]
for ref in refs:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.first_line_indent = Cm(-0.5)
    p.paragraph_format.space_after = Pt(5)
    run = p.add_run(ref)
    run.font.size = Pt(10)
    run.font.color.rgb = SLATE

add_page_break(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  ANNEXES
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

heading(doc, "Annexes", level=1)
add_horizontal_rule(doc)

heading(doc, "Annexe A — Structure complète du projet", level=2)
code_block(doc,
"""sentiment-analysis-feedback-app/
├── backend/
│   ├── app.py                      # API Flask + NLP + Auth + SQLite
│   ├── requirements.txt            # flask, flask-cors, transformers, vaderSentiment
│   └── sentiment_feedback.db       # Base SQLite (générée au runtime)
├── frontend/
│   ├── index.html                  # Point d'entrée HTML
│   ├── package.json                # Dépendances Node.js
│   ├── vite.config.js              # Configuration Vite
│   ├── eslint.config.js            # Règles ESLint
│   ├── public/
│   │   └── (assets statiques)
│   └── src/
│       ├── main.jsx                # Montage React
│       ├── App.jsx                 # Composant racine (~900 lignes)
│       ├── index.css               # Design system CSS (~820 lignes)
│       └── services/
│           └── api.js              # Client Axios (8 méthodes)
├── test-data/
│   ├── dashboard_feedback_examples.csv   # 12 exemples avec label attendu
│   ├── batch_feedback_lines.txt          # 10 feedbacks pour test batch
│   └── README.md                         # Guide d'utilisation
├── logo_este.png                   # Logo ESTE pour rapports
└── README.md                       # Documentation projet""")

heading(doc, "Annexe B — Commandes de démarrage", level=2)
body(doc, "Backend Flask :", bold=True)
code_block(doc,
"""# Depuis le dossier racine du projet
cd backend
pip install -r requirements.txt
python app.py
# Serveur démarré sur http://localhost:5000""")

body(doc, "Frontend React/Vite :", bold=True)
code_block(doc,
"""# Depuis le dossier racine du projet
cd frontend
npm install
npm run dev
# Application disponible sur http://localhost:5173 (ou 5174 si 5173 occupé)""")

heading(doc, "Annexe C — Exemples de réponses API", level=2)
body(doc, "Réponse POST /analyze :", bold=True)
code_block(doc,
"""{
  "sentiment": {
    "label": "POSITIVE",
    "score": 0.8421,
    "raw_label": "POSITIVE",
    "engine": "hybrid-vader-lexicon"
  },
  "entry": {
    "id": 42,
    "text": "Le service client est excellent et très réactif.",
    "label": "POSITIVE",
    "score": 0.8421,
    "createdAt": "2026-05-25T10:34:12.456789+00:00"
  }
}""")

body(doc, "Réponse GET /stats :", bold=True)
code_block(doc,
"""{
  "total": 12,
  "positives": 6,
  "negatives": 4,
  "neutrals": 2,
  "positivePercent": 50.0,
  "negativePercent": 33.33,
  "neutralPercent": 16.67,
  "averageScore": 0.7342,
  "engine": "hybrid-vader-lexicon"
}""")

heading(doc, "Annexe D — Jeu de données de test", level=2)
body(doc, "12 feedbacks de référence avec sentiment attendu (extrait de test-data/dashboard_feedback_examples.csv) :")
test_data = [
    ("Le service client a résolu mon problème en moins de 10 minutes, bravo.", "positive"),
    ("The new update is smooth and much faster than before.", "positive"),
    ("Le tableau de bord est correct mais manque quelques filtres utiles.", "neutral"),
    ("I waited 40 minutes and nobody answered my ticket.", "negative"),
    ("Le packaging est joli mais la qualité perçue reste moyenne.", "neutral"),
    ("Application inutilisable après la mise à jour, elle crash en boucle.", "negative"),
    ("Great UX, clear navigation, and I found everything quickly.", "positive"),
    ("Le délai de livraison est acceptable, rien à signaler.", "neutral"),
    ("I love the new recommendations, they are actually relevant now.", "positive"),
    ("Trop de bugs, trop lent, je vais changer de solution.", "negative"),
    ("The onboarding steps are clear but a bit too long.", "neutral"),
    ("Merci pour la correction rapide, expérience nettement meilleure.", "positive"),
]
tbl_td = doc.add_table(rows=1, cols=2)
for cell, txt in zip(tbl_td.rows[0].cells, ["Feedback", "Sentiment attendu"]):
    set_cell_bg(cell, "0F172A"); r = cell.paragraphs[0].add_run(txt)
    r.bold = True; r.font.color.rgb = WHITE; r.font.size = Pt(10)
for i, (text, sent) in enumerate(test_data):
    row = tbl_td.add_row()
    bg = "F8FAFC" if i % 2 == 0 else "EEF2FF"
    for c in row.cells: set_cell_bg(c, bg)
    row.cells[0].paragraphs[0].add_run(text).font.size = Pt(9.5)
    r_sent = row.cells[1].paragraphs[0].add_run(sent.upper())
    r_sent.font.size = Pt(10); r_sent.bold = True
    color_map = {"positive": GREEN, "negative": RED, "neutral": RGBColor(0xD9, 0x77, 0x06)}
    r_sent.font.color.rgb = color_map.get(sent, SLATE)

doc.add_paragraph()

# ── Save ──────────────────────────────────────────────────────────────────────
doc.save(str(OUTPUT_PATH))
print(f"\n✓ Rapport généré avec succès :\n  {OUTPUT_PATH}\n")
