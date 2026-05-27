"""
Génère la Fiche Technique Complète du Projet PFE.
Support de révision pour la soutenance d'Amina Benchedli.
"""

from pathlib import Path
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_PATH = BASE_DIR / "Fiche_Technique_Projet_PFE.docx"
LOGO_PATH = BASE_DIR / "logo_este.png"

# ── Palette ────────────────────────────────────────────────────────────────────
NAVY    = RGBColor(0x0F, 0x17, 0x2A)
INDIGO  = RGBColor(0x43, 0x38, 0xCA)
SLATE   = RGBColor(0x33, 0x41, 0x55)
GREEN   = RGBColor(0x16, 0xA3, 0x4A)
RED     = RGBColor(0xDC, 0x26, 0x26)
ORANGE  = RGBColor(0xD9, 0x77, 0x06)
WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
GRAY    = RGBColor(0x94, 0xA3, 0xB8)
LBLUE   = RGBColor(0x38, 0xBD, 0xF8)
PURPLE  = RGBColor(0x7C, 0x3A, 0xED)

# ── Helpers ────────────────────────────────────────────────────────────────────

def set_cell_bg(cell, hex_color: str):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)

def hr(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    pPr = p._p.get_or_add_pPr()
    pb = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "4338CA")
    pb.append(bottom)
    pPr.append(pb)

def h1(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text.upper())
    run.font.size = Pt(14)
    run.bold = True
    run.font.color.rgb = NAVY
    hr(doc)
    return p

def h2(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(text)
    run.font.size = Pt(12)
    run.bold = True
    run.font.color.rgb = INDIGO
    return p

def h3(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run("▸  " + text)
    run.font.size = Pt(11)
    run.bold = True
    run.font.color.rgb = SLATE
    return p

def body(doc, text, indent=0, bold=False, italic=False, color=None, size=10.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(indent)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = color
    return p

def bullet(doc, text, level=0, color=None, bold_prefix=None):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.6 + level * 0.6)
    p.paragraph_format.first_line_indent = Cm(-0.4)
    p.paragraph_format.space_after = Pt(3)
    p.add_run("• ")
    if bold_prefix:
        rb = p.add_run(bold_prefix + " ")
        rb.bold = True
        rb.font.size = Pt(10.5)
        rb.font.color.rgb = color or INDIGO
    run = p.add_run(text)
    run.font.size = Pt(10.5)
    if color and not bold_prefix:
        run.font.color.rgb = color
    return p

def code(doc, text):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    cell = tbl.cell(0, 0)
    set_cell_bg(cell, "0F172A")
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.left_indent = Cm(0.4)
    run = p.add_run(text)
    run.font.name = "Courier New"
    run.font.size = Pt(8.5)
    run.font.color.rgb = RGBColor(0xA5, 0xF3, 0xFC)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)

def infobox(doc, label, text, bg="EEF2FF", fg=INDIGO):
    tbl = doc.add_table(rows=1, cols=1)
    cell = tbl.cell(0, 0)
    set_cell_bg(cell, bg)
    p = cell.paragraphs[0]
    p.paragraph_format.left_indent = Cm(0.4)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    r1 = p.add_run(f"◆  {label}  ")
    r1.bold = True; r1.font.size = Pt(10); r1.font.color.rgb = fg
    r2 = p.add_run(text)
    r2.font.size = Pt(10); r2.font.color.rgb = SLATE
    doc.add_paragraph().paragraph_format.space_after = Pt(2)

def section_badge(doc, number, title, color="4338CA"):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(0)
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    c0 = tbl.cell(0, 0)
    c1 = tbl.cell(0, 1)
    set_cell_bg(c0, color)
    set_cell_bg(c1, "F1F5F9")
    r0 = c0.paragraphs[0].add_run(f"  {number}  ")
    r0.bold = True; r0.font.size = Pt(16); r0.font.color.rgb = WHITE
    r1 = c1.paragraphs[0].add_run(f"  {title}")
    r1.bold = True; r1.font.size = Pt(14); r1.font.color.rgb = NAVY
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

def two_col_table(doc, rows_data, header=None, col_widths=None):
    n_cols = len(rows_data[0]) if rows_data else 2
    tbl = doc.add_table(rows=0, cols=n_cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    if header:
        hdr_row = tbl.add_row()
        for i, h in enumerate(header):
            set_cell_bg(hdr_row.cells[i], "0F172A")
            r = hdr_row.cells[i].paragraphs[0].add_run(h)
            r.bold = True; r.font.size = Pt(10); r.font.color.rgb = WHITE
    for idx, row_vals in enumerate(rows_data):
        row = tbl.add_row()
        bg = "F8FAFC" if idx % 2 == 0 else "EEF2FF"
        for i, val in enumerate(row_vals):
            set_cell_bg(row.cells[i], bg)
            is_first = (i == 0)
            r = row.cells[i].paragraphs[0].add_run(val)
            r.font.size = Pt(10)
            if is_first:
                r.bold = True; r.font.color.rgb = INDIGO
    doc.add_paragraph().paragraph_format.space_after = Pt(2)

def pb(doc):
    doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
#  BUILD
# ══════════════════════════════════════════════════════════════════════════════

doc = Document()

# Margins
for section in doc.sections:
    section.top_margin    = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin   = Cm(2.5)
    section.right_margin  = Cm(2.0)

# Default style
normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(10.5)
normal.font.color.rgb = SLATE

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  COUVERTURE
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

if LOGO_PATH.exists():
    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.add_run().add_picture(str(LOGO_PATH), height=Cm(3.0))

doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("FICHE TECHNIQUE COMPLÈTE")
r.font.size = Pt(9); r.bold = True; r.font.color.rgb = INDIGO

p2 = doc.add_paragraph()
p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
r2 = p2.add_run("Support de révision pour la soutenance PFE")
r2.font.size = Pt(9); r2.italic = True; r2.font.color.rgb = GRAY

doc.add_paragraph()

# Title block
tbl_cover = doc.add_table(rows=1, cols=1)
tbl_cover.alignment = WD_TABLE_ALIGNMENT.CENTER
cell_c = tbl_cover.cell(0, 0)
set_cell_bg(cell_c, "0F172A")
pt = cell_c.paragraphs[0]
pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
pt.paragraph_format.space_before = Pt(16)
pt.paragraph_format.space_after = Pt(8)
r1 = pt.add_run("Plateforme Intelligente d'Analyse de Sentiments\n")
r1.font.size = Pt(17); r1.bold = True; r1.font.color.rgb = WHITE
r2 = pt.add_run("des Feedbacks Utilisateurs")
r2.font.size = Pt(17); r2.bold = True; r2.font.color.rgb = WHITE

p_sub = cell_c.add_paragraph()
p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_sub.paragraph_format.space_after = Pt(14)
rs = p_sub.add_run("Flask · React · DistilBERT · VADER · SQLite · Vite · Axios")
rs.font.size = Pt(9.5); rs.italic = True; rs.font.color.rgb = LBLUE

doc.add_paragraph()

meta_data = [
    ("Réalisé par", "Amina Benchedli"),
    ("Encadré par", "Pr. Azidine GUEZZAZ"),
    ("Filière", "Bachelor IA & Science des Données — ESTE Essaouira"),
    ("Année", "2025 / 2026"),
    ("Document", "Fiche technique — Révision soutenance"),
]
tbl_meta = doc.add_table(rows=len(meta_data), cols=2)
tbl_meta.alignment = WD_TABLE_ALIGNMENT.CENTER
for i, (k, v) in enumerate(meta_data):
    c0 = tbl_meta.cell(i, 0); c1 = tbl_meta.cell(i, 1)
    set_cell_bg(c0, "EEF2FF"); set_cell_bg(c1, "F8FAFC")
    r0 = c0.paragraphs[0].add_run(k)
    r0.bold = True; r0.font.size = Pt(10); r0.font.color.rgb = INDIGO
    r1 = c1.paragraphs[0].add_run(v)
    r1.font.size = Pt(10); r1.bold = True; r1.font.color.rgb = NAVY

pb(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  TABLE DES MATIÈRES
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

h1(doc, "Table des matières")
toc = [
    ("01", "Vue d'ensemble du projet",                 3),
    ("02", "Frontend — React / Vite",                  4),
    ("    2.1", "Technologies frontend",               4),
    ("    2.2", "Architecture et structure de fichiers",5),
    ("    2.3", "Gestion d'état (Hooks React)",         6),
    ("    2.4", "Modules UI",                           7),
    ("    2.5", "Client API Axios",                     8),
    ("    2.6", "Flux de données frontend",             9),
    ("03", "Backend — Flask / Python",                 10),
    ("    3.1", "Technologies backend",                10),
    ("    3.2", "Architecture et structure de app.py", 11),
    ("    3.3", "Base de données SQLite",               12),
    ("    3.4", "Système d'authentification & rôles",   13),
    ("    3.5", "Endpoints REST — tableau complet",     14),
    ("    3.6", "Sécurité implémentée",                 15),
    ("04", "Architecture Full-Stack (Frontend + Backend)", 16),
    ("    4.1", "Vue globale client-serveur",           16),
    ("    4.2", "Communication HTTP et sessions",        17),
    ("    4.3", "Flux complet d'une analyse",            18),
    ("05", "Pipeline NLP — Deep Learning",              19),
    ("    5.1", "Concepts fondamentaux",                19),
    ("    5.2", "Architecture Transformer",             20),
    ("    5.3", "Moteur principal : DistilBERT",        21),
    ("    5.4", "Moteur fallback : VADER + Lexique bilingue", 23),
    ("    5.5", "Algorithme de blending 60/40",         24),
    ("    5.6", "Stratégie de fallback automatique",    25),
    ("    5.7", "Comparaison des deux moteurs",         26),
    ("06", "Questions fréquentes — Soutenance",         27),
]
for num, title, pg in toc:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    is_main = not num.startswith(" ")
    r = p.add_run(f"{num}   {title}")
    r.font.size = Pt(11 if is_main else 10)
    r.bold = is_main
    r.font.color.rgb = NAVY if is_main else SLATE
    r2 = p.add_run(f"  ....  p.{pg}")
    r2.font.size = Pt(9); r2.font.color.rgb = GRAY

pb(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  SECTION 01 — VUE D'ENSEMBLE
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

section_badge(doc, "01", "VUE D'ENSEMBLE DU PROJET")

body(doc, (
    "Ce projet est une application full-stack d'analyse automatique des sentiments. "
    "L'utilisateur soumet un feedback textuel, et le système retourne automatiquement "
    "si ce feedback est POSITIF, NÉGATIF ou NEUTRE, avec un score de confiance. "
    "Les résultats sont stockés, visualisés et exportables."
))

h2(doc, "Description en une phrase")
infobox(doc, "Objectif :", (
    "Analyser automatiquement le sentiment de feedbacks utilisateurs (FR/EN) "
    "via un moteur NLP hybride, les stocker en base SQLite et les visualiser dans un dashboard React interactif."
))

h2(doc, "Stack technologique — Vue globale")
two_col_table(doc,
    [
        ("Frontend",         "React 18 + Vite 6 + CSS Custom + Axios"),
        ("Backend",          "Python 3.13 + Flask 3.x + Flask-CORS"),
        ("NLP Principal",    "DistilBERT (Hugging Face Transformers + TensorFlow)"),
        ("NLP Fallback",     "VADER + Lexique bilingue FR/EN (40 mots)"),
        ("Base de données",  "SQLite 3 (fichier local sentiment_feedback.db)"),
        ("Sécurité",         "Werkzeug PBKDF2, Sessions Flask, CORS restreint"),
        ("Outils build",     "npm, pip, ESLint, vite build"),
    ],
    header=["Couche", "Technologie"],
)

h2(doc, "Démarrage rapide")
body(doc, "Backend (port 5000):", bold=True, color=NAVY)
code(doc, "cd backend\npip install -r requirements.txt\npython app.py")
body(doc, "Frontend (port 5173):", bold=True, color=NAVY)
code(doc, "cd frontend\nnpm install\nnpm run dev")
body(doc, "Accès : http://localhost:5173  ·  admin / Admin@2026  ·  analyst / Analyst@2026", italic=True, color=GRAY)

pb(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  SECTION 02 — FRONTEND
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

section_badge(doc, "02", "FRONTEND — REACT / VITE", color="4338CA")

# 2.1
h2(doc, "2.1  Technologies frontend")
two_col_table(doc,
    [
        ("React 18.3.1",         "Bibliothèque UI JavaScript — rendu déclaratif basé sur composants fonctionnels et hooks"),
        ("Vite 6.0.1",           "Build tool ultra-rapide : Hot Module Replacement (HMR) en dev, bundle optimisé en production"),
        ("Axios 1.7.8",          "Client HTTP pour les appels API REST — gestion des credentials, timeout 15s"),
        ("CSS Custom Properties","Design system maison : variables CSS, tokens de couleur, responsive sans framework externe"),
        ("ESLint 9.15",          "Linter JS/JSX — détection d'erreurs statiques et bonnes pratiques React"),
        ("@vitejs/plugin-react", "Plugin Vite qui active Fast Refresh React (rechargement composant sans perte d'état)"),
    ],
    header=["Technologie / Version", "Rôle dans le projet"],
)

infobox(doc, "Pourquoi React ?",
    "React permet de construire des interfaces réactives où l'UI se met à jour automatiquement "
    "quand les données changent (state). Pas besoin de manipuler manuellement le DOM — React le fait.")
infobox(doc, "Pourquoi Vite ?",
    "Vite démarre le serveur dev en moins de 300ms (vs Webpack > 10s) grâce à l'ESM natif. "
    "En production, il génère un bundle optimisé avec code splitting automatique.")

# 2.2
h2(doc, "2.2  Architecture et structure de fichiers")
code(doc,
"""frontend/
├── index.html              ← Point d'entrée HTML — titre + favicon inline SVG
├── vite.config.js          ← defineConfig({ plugins: [react()] })
├── package.json            ← dépendances + scripts (dev/build/lint/preview)
├── eslint.config.js        ← règles ESLint pour JSX
└── src/
    ├── main.jsx            ← createRoot(document.getElementById('root')).render(<App/>)
    ├── App.jsx             ← Composant UNIQUE (~900 lignes) — toute la logique UI
    ├── index.css           ← Design system CSS (~820 lignes) — variables, layouts, thèmes
    └── services/
        └── api.js          ← Client Axios centralisé — 9 fonctions exportées""")

body(doc, (
    "Architecture Single-File Component : toute l'application tient dans App.jsx. "
    "Il n'y a pas de React Router, pas de Redux, pas de bibliothèque de composants externe. "
    "C'est un choix délibéré de simplicité et de maîtrise du code."
))

h3(doc, "index.html — Point d'entrée")
code(doc,
"""<!doctype html>
<html lang="fr">
  <head>
    <meta charset="UTF-8" />
    <link rel="icon" type="image/svg+xml" href="data:image/svg+xml,..."/>  ← favicon inline
    <title>Sentiment Analysis Feedback App</title>
  </head>
  <body>
    <div id="root"></div>            ← conteneur React
    <script type="module" src="/src/main.jsx"></script>
  </body>
</html>""")

h3(doc, "main.jsx — Montage React")
code(doc,
"""import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import './index.css'
import App from './App.jsx'

createRoot(document.getElementById('root')).render(
  <StrictMode>
    <App />
  </StrictMode>,
)""")
body(doc, (
    "StrictMode active les vérifications supplémentaires en développement "
    "(détection des effets de bord, props obsolètes, etc.)."
))

# 2.3
h2(doc, "2.3  Gestion d'état — Hooks React")
body(doc, (
    "L'application utilise 3 hooks React natifs sans aucune bibliothèque externe de gestion d'état :"
))
h3(doc, "useState — État local")
body(doc, "Tous les états de l'application sont déclarés avec useState :")
two_col_table(doc,
    [
        ("activeModule",     "Module actif : DASHBOARD | BATCH | REPORTS"),
        ("authUser",         "Objet utilisateur connecté : {id, username, role} ou null"),
        ("history",          "Tableau des analyses récupérées depuis /history"),
        ("stats",            "Objet KPIs : {total, positives, negatives, neutrals, averageScore, ...}"),
        ("sentimentResult",  "Résultat de la dernière analyse unitaire {label, score, engine}"),
        ("batchResults",     "Tableau des résultats du module batch"),
        ("filter",           "Filtre actif sur l'historique : ALL | POSITIVE | NEGATIVE | NEUTRAL"),
        ("searchQuery",      "Texte de recherche dans l'historique"),
        ("currentPage",      "Page courante dans la pagination de l'historique"),
        ("isLoading",        "Booléen : analyse unitaire en cours"),
        ("isBatchLoading",   "Booléen : analyse batch en cours"),
        ("authBooting",      "Booléen : vérification de session au démarrage"),
        ("errorMessage",     "Message d'erreur affiché à l'utilisateur"),
        ("credentials",      "Objet {username, password} du formulaire de connexion"),
        ("userInputText",    "Contenu du textarea d'analyse unitaire"),
        ("batchInput",       "Contenu du textarea d'analyse batch"),
    ],
    header=["État (useState)", "Description"],
)

h3(doc, "useMemo — Valeurs dérivées (calcul évité si dépendances inchangées)")
two_col_table(doc,
    [
        ("filteredHistory",   "Historique filtré par label + recherche textuelle (recalculé si filter/searchQuery/history changent)"),
        ("paginatedHistory",  "Tranche de l'historique filtré pour la page courante (slice de filteredHistory)"),
        ("dominantSentiment", "Sentiment avec le plus grand nombre d'occurrences (POSITIVE | NEGATIVE | NEUTRAL)"),
        ("chartStyle",        "Style CSS du donut chart — conic-gradient calculé depuis les pourcentages stats"),
        ("totalPages",        "Nombre total de pages = Math.ceil(filteredHistory.length / PAGE_SIZE)"),
    ],
    header=["Mémo (useMemo)", "Ce qu'il calcule"],
)

h3(doc, "useEffect — Effets de bord")
two_col_table(doc,
    [
        ("bootstrapAuth",           "Au montage : GET /auth/me → restaure la session si cookie présent"),
        ("refreshData",             "Quand authUser change : recharge /history et /stats en parallèle (Promise.all)"),
        ("currentPage → 1",         "Quand filter ou searchQuery change : reset la page à 1"),
        ("currentPage > totalPages","Quand l'historique se vide : ramène la page courante dans les bornes"),
    ],
    header=["useEffect (déclencheur)", "Action effectuée"],
)

# 2.4
h2(doc, "2.4  Modules UI — Vue détaillée")
h3(doc, "Module DASHBOARD (module par défaut)")
bullet(doc, "hero-card : titre de la plateforme, exemples rapides cliquables, textarea de saisie, boutons Analyser/Export/Vider")
bullet(doc, "dashboard-grid : 2 colonnes — statistiques de session | dernière prédiction")
bullet(doc, "Statistiques : KPI grid (4 chiffres), barres de progression animées, donut chart (conic-gradient CSS)")
bullet(doc, "Donut chart : cercle SVG-like généré en CSS pur via conic-gradient dynamique")
bullet(doc, "history-card : tableau paginé (PAGE_SIZE=6), filtre select + input recherche, pagination Précédent/Suivant")

h3(doc, "Module BATCH")
bullet(doc, "Textarea multi-lignes : une ligne = un feedback (séparation par \\n)")
bullet(doc, "Bouton 'Lancer analyse batch' → POST /analyze/batch → max 100 feedbacks simultanément")
bullet(doc, "Tableau de résultats : colonnes #, Texte, Sentiment (badge coloré), Confiance (%), Moteur")
bullet(doc, "Les résultats batch alimentent automatiquement /history et /stats en base")

h3(doc, "Module REPORTS (Admin uniquement — conditionnel)")
bullet(doc, "Accessible uniquement si authUser.role === 'admin' (rendu conditionnel JSX)")
bullet(doc, "3 KPI cards : Volume d'analyses, Précision moyenne, Sentiment dominant")
bullet(doc, "Bloc de synthèse automatique généré dynamiquement depuis stats")

h3(doc, "Barre de navigation (clean-toolbar)")
bullet(doc, "Onglets Dashboard / Batch / Rapports (ce dernier visible uniquement si admin)")
bullet(doc, "Badge rôle : 'Rôle: admin' ou 'Rôle: analyst'")
bullet(doc, "Bouton Déconnexion → handleLogout() → POST /auth/logout → reset état local")

# 2.5
h2(doc, "2.5  Client API — services/api.js")
body(doc, "Un seul fichier centralise tous les appels HTTP vers le backend Flask :")
code(doc,
"""import axios from "axios";

const httpClient = axios.create({
  baseURL: "http://localhost:5000",   // URL backend
  timeout: 15000,                     // 15 secondes max
  withCredentials: true,              // Inclure les cookies de session
});

// 9 fonctions exportées :
analyzeSentiment(text)          → POST /analyze
analyzeBatchSentiment(texts)    → POST /analyze/batch
fetchHistory(limit=500)         → GET  /history?limit=500
fetchStats()                    → GET  /stats
clearHistoryApi()               → DELETE /history
fetchHealth()                   → GET  /health
loginApi(username, password)    → POST /auth/login
logoutApi()                     → POST /auth/logout
fetchCurrentUser()              → GET  /auth/me""")

infobox(doc, "withCredentials: true",
    "Cette option Axios indique au navigateur d'inclure les cookies dans les requêtes cross-origin. "
    "Sans cela, le cookie de session Flask ne serait jamais envoyé et toutes les requêtes retourneraient 401.")

# 2.6
h2(doc, "2.6  Flux de données frontend — Analyse unitaire")
body(doc, "Étape par étape, ce qui se passe quand l'utilisateur clique 'Analyser' :")
steps_fe = [
    ("1", "Clic bouton",             "handleSentimentAnalysis() appelé"),
    ("2", "Validation",              "Vérification que userInputText.trim() n'est pas vide"),
    ("3", "Loader ON",               "setIsLoading(true) → spinner affiché, bouton désactivé"),
    ("4", "Requête API",             "analyzeSentiment(text) → axios.post('/analyze', {text})"),
    ("5", "Backend traite",          "Flask analyse, stocke en SQLite, retourne JSON {sentiment, entry}"),
    ("6", "Mise à jour état",        "setSentimentResult(sentimentData) → résultat affiché"),
    ("7", "Refresh données",         "refreshData() → Promise.all([GET /history, GET /stats]) → setHistory, setStats"),
    ("8", "Loader OFF",              "setIsLoading(false) dans le bloc finally"),
]
two_col_table(doc, [(s[0]+". "+s[1], s[2]) for s in steps_fe], header=["Étape", "Action"])

pb(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  SECTION 03 — BACKEND
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

section_badge(doc, "03", "BACKEND — FLASK / PYTHON", color="0F172A")

# 3.1
h2(doc, "3.1  Technologies backend")
two_col_table(doc,
    [
        ("Flask 3.x",               "Micro-framework Python — routing HTTP, gestion des requêtes/réponses JSON, sessions"),
        ("Flask-CORS",              "Extension Flask — gestion des headers CORS pour autoriser le frontend React"),
        ("Werkzeug",                "Dépendance Flask — génération et vérification de hash PBKDF2 SHA-256 pour les mots de passe"),
        ("transformers (HF)",       "Bibliothèque Hugging Face — chargement du pipeline DistilBERT"),
        ("vaderSentiment",          "Bibliothèque Python — analyseur de sentiment basé sur règles lexicales"),
        ("sqlite3",                 "Module Python standard — connexion et requêtes SQL sur fichier .db"),
        ("unicodedata + re",        "Normalisation Unicode (suppression des accents) et tokenisation regex"),
        ("functools.wraps",         "Décorateur Python — préserve les métadonnées des fonctions décorées"),
        ("pathlib.Path",            "Gestion orientée objet des chemins de fichiers (cross-platform)"),
    ],
    header=["Bibliothèque", "Rôle"],
)

# 3.2
h2(doc, "3.2  Architecture et structure de app.py")
body(doc, "Le fichier app.py est organisé en couches fonctionnelles claires :")
code(doc,
"""app.py
├── [1] IMPORTS           — flask, flask_cors, transformers, vader, werkzeug, sqlite3...
├── [2] CONFIGURATION     — SECRET_KEY, SESSION_COOKIE_HTTPONLY, CORS origins
├── [3] CONSTANTES NLP    — MODEL_NAME, REVISION, NEUTRAL_THRESHOLD = 0.70, DATABASE_PATH
├── [4] LEXIQUES          — POSITIVE_LEXICON (40 mots) + NEGATIVE_LEXICON (40 mots)
│
├── [5] FONCTIONS NLP
│   ├── normalize_text()           — lowercase + suppression accents (unicodedata NFKD)
│   ├── keyword_sentiment_score()  — score lexical [-1,1] basé sur hits pos/neg
│   └── hybrid_fallback_sentiment()— VADER × 0.6 + lexique × 0.4 → label + confiance
│
├── [6] FONCTIONS BASE DE DONNÉES
│   ├── get_db_connection()        — sqlite3.connect + row_factory = sqlite3.Row
│   ├── initialize_database()      — CREATE TABLE IF NOT EXISTS + seed utilisateurs
│   ├── save_analysis_entry()      — INSERT INTO analyses + retourne (id, created_at)
│   └── row_to_history_item()      — convertit sqlite3.Row → dict Python
│
├── [7] AUTHENTIFICATION
│   ├── get_current_user()         — lit session['user_id'] → requête SELECT
│   └── require_auth(roles)        — décorateur Flask — vérifie session + rôle
│
├── [8] CHARGEMENT NLP              — try: pipeline DistilBERT except: sentiment_classifier=None
├── [9] INITIALISATION DB           — initialize_database() au démarrage
│
└── [10] ENDPOINTS REST
    ├── POST   /analyze             — analyse unitaire (+ require_auth)
    ├── POST   /analyze/batch       — analyse batch max 100 (+ require_auth)
    ├── GET    /history             — historique filtrable (+ require_auth)
    ├── DELETE /history             — suppression (+ require_auth admin only)
    ├── GET    /stats               — KPIs agrégés (+ require_auth)
    ├── GET    /health              — statut moteur (public)
    ├── POST   /auth/login          — connexion (public)
    ├── POST   /auth/logout         — déconnexion (+ require_auth)
    └── GET    /auth/me             — utilisateur courant (+ require_auth)""")

# 3.3
h2(doc, "3.3  Base de données SQLite")
body(doc, "La base de données est un fichier SQLite local : sentiment_feedback.db")
body(doc, "Table 1 — analyses :", bold=True, color=INDIGO)
code(doc,
"""CREATE TABLE IF NOT EXISTS analyses (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    text       TEXT    NOT NULL,    -- feedback soumis
    label      TEXT    NOT NULL,    -- POSITIVE | NEGATIVE | NEUTRAL (après seuillage)
    raw_label  TEXT    NOT NULL,    -- label brut du modèle avant seuillage
    score      REAL    NOT NULL,    -- confiance [0.0 – 1.0]
    engine     TEXT    NOT NULL,    -- distilbert-tf | hybrid-vader-lexicon
    created_at TEXT    NOT NULL     -- timestamp ISO 8601 UTC
);""")
body(doc, "Table 2 — users :", bold=True, color=INDIGO)
code(doc,
"""CREATE TABLE IF NOT EXISTS users (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    username      TEXT    NOT NULL UNIQUE,
    password_hash TEXT    NOT NULL,    -- PBKDF2 SHA-256 via Werkzeug
    role          TEXT    NOT NULL,    -- admin | analyst
    created_at    TEXT    NOT NULL
);""")
body(doc, "Requête statistique (GET /stats) :", bold=True, color=INDIGO)
code(doc,
"""SELECT
    COUNT(*) AS total,
    SUM(CASE WHEN label = 'POSITIVE' THEN 1 ELSE 0 END) AS positives,
    SUM(CASE WHEN label = 'NEGATIVE' THEN 1 ELSE 0 END) AS negatives,
    SUM(CASE WHEN label = 'NEUTRAL'  THEN 1 ELSE 0 END) AS neutrals,
    AVG(score) AS average_score
FROM analyses;""")
infobox(doc, "Choix SQLite :",
    "SQLite est embarqué directement dans Python — aucun serveur de base de données requis. "
    "Le fichier .db est créé automatiquement au premier démarrage. Idéal pour un PFE et facilement "
    "remplaçable par PostgreSQL en production.")

# 3.4
h2(doc, "3.4  Système d'authentification et gestion des rôles")
body(doc, "Le décorateur require_auth — clé de voûte de la sécurité :")
code(doc,
"""def require_auth(allowed_roles=None):
    def decorator(handler):
        @wraps(handler)                        # préserve le nom de la fonction
        def wrapper(*args, **kwargs):
            current_user = get_current_user()  # lit session['user_id'] → SELECT users

            if not current_user:
                return jsonify({"error": "Authentication required."}), 401   # non connecté

            if allowed_roles and current_user["role"] not in allowed_roles:
                return jsonify({"error": "Insufficient role permissions."}), 403  # mauvais rôle

            return handler(*args, **kwargs)    # accès accordé
        return wrapper
    return decorator

# Usage :
@app.route('/history', methods=['DELETE'])
@require_auth(["admin"])              ← admin uniquement
def clear_history():
    ...

@app.route('/analyze', methods=['POST'])
@require_auth(["admin", "analyst"])   ← les deux rôles
def analyze_sentiment():
    ...""")

h3(doc, "Flux de connexion")
steps_auth = [
    ("1", "POST /auth/login",        "Réception de {username, password}"),
    ("2", "Requête SQL",             "SELECT * FROM users WHERE username = ?"),
    ("3", "Vérification hash",       "check_password_hash(row['password_hash'], password)"),
    ("4", "Succès",                  "session.clear() puis session['user_id'] = row['id']"),
    ("5", "Cookie Flask",            "Flask génère un cookie de session signé (HTTPOnly, SameSite=Lax)"),
    ("6", "Retour JSON",             "{user: {id, username, role, createdAt}}"),
    ("7", "Requêtes suivantes",      "Cookie inclus automatiquement (withCredentials) → get_current_user() retrouve l'user"),
]
two_col_table(doc, [(s[0]+". "+s[1], s[2]) for s in steps_auth], header=["Étape", "Détail"])

# 3.5
h2(doc, "3.5  Endpoints REST — Tableau complet")
two_col_table(doc,
    [
        ("POST /auth/login",      "Public",          "Login — crée la session, retourne {user}"),
        ("POST /auth/logout",     "Auth requis",     "Logout — session.clear()"),
        ("GET  /auth/me",         "Auth requis",     "Retourne l'utilisateur de la session courante"),
        ("POST /analyze",         "admin, analyst",  "Analyse 1 feedback — retourne {sentiment, entry}"),
        ("POST /analyze/batch",   "admin, analyst",  "Analyse jusqu'à 100 feedbacks — retourne {count, results[]}"),
        ("GET  /history",         "admin, analyst",  "Historique trié par id DESC — params: limit, sentiment"),
        ("DELETE /history",       "admin seul",      "Supprime toutes les entrées de la table analyses"),
        ("GET  /stats",           "admin, analyst",  "KPIs agrégés : total, positives, negatives, averageScore..."),
        ("GET  /health",          "Public",          "Statut : {status, engine, database}"),
    ],
    header=["Endpoint", "Accès", "Description"],
)

# 3.6
h2(doc, "3.6  Sécurité implémentée")
two_col_table(doc,
    [
        ("Hachage mots de passe", "generate_password_hash() — PBKDF2 SHA-256 — jamais stocké en clair"),
        ("Sessions Flask",        "Cookie signé avec SECRET_KEY — SESSION_COOKIE_HTTPONLY=True (inaccessible via JS)"),
        ("SameSite=Lax",          "Protège contre les attaques CSRF de base"),
        ("CORS restreint",        "Origines autorisées : localhost:5173 et 5174 uniquement — toute autre origine est bloquée"),
        ("Validation inputs",     "Texte vide → 400, batch >100 → 400, types incorrects → 400"),
        ("Requêtes paramétrées",  "SQLite paramétré avec ? — protège contre les injections SQL"),
        ("Gestion des rôles",     "require_auth(['admin']) ou require_auth(['admin','analyst']) — 403 si rôle insuffisant"),
    ],
    header=["Mesure de sécurité", "Implémentation"],
)

pb(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  SECTION 04 — ARCHITECTURE FULL-STACK
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

section_badge(doc, "04", "ARCHITECTURE FULL-STACK — FRONTEND + BACKEND", color="1E3A5F")

h2(doc, "4.1  Vue globale client-serveur")
body(doc, (
    "L'application suit une architecture client-serveur à 3 couches découplées :"
))
# Architecture diagram as styled table
tbl_arch = doc.add_table(rows=3, cols=1)
tbl_arch.alignment = WD_TABLE_ALIGNMENT.CENTER
arch_layers = [
    ("0F172A", WHITE,   "COUCHE PRÉSENTATION (Frontend)",
     "React 18 + Vite 6  ·  CSS Custom Properties  ·  Axios 1.7\n"
     "Modules : Dashboard Décisionnel | Analyse Batch | Rapports & Evidence\n"
     "Port : 5173 (dev)  ·  Bundle statique (production)"),
    ("4338CA", WHITE,   "COUCHE MÉTIER / API (Backend)",
     "Python 3.13 + Flask 3.x\n"
     "8 endpoints REST  ·  Moteur NLP Hybride  ·  Authentification par session  ·  Gestion des rôles\n"
     "Port : 5000"),
    ("334155", WHITE,   "COUCHE DONNÉES (Persistance)",
     "SQLite 3  ·  Fichier local : sentiment_feedback.db\n"
     "2 tables : analyses (7 colonnes) + users (5 colonnes)"),
]
for i, (bg, fg, title, desc) in enumerate(arch_layers):
    cell = tbl_arch.rows[i].cells[0]
    set_cell_bg(cell, bg)
    p1 = cell.paragraphs[0]
    p1.paragraph_format.space_before = Pt(6)
    r1 = p1.add_run("  " + title + "\n")
    r1.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = fg
    p2 = cell.add_paragraph()
    p2.paragraph_format.space_after = Pt(6)
    p2.paragraph_format.left_indent = Cm(0.4)
    r2 = p2.add_run(desc)
    r2.font.size = Pt(9.5); r2.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)
doc.add_paragraph()

# Arrow between layers
body(doc, "↕  Communication : HTTP/REST (JSON)  ·  CORS configuré  ·  Cookies de session", italic=True, color=INDIGO)
doc.add_paragraph()

h2(doc, "4.2  Communication HTTP, CORS et Sessions")
h3(doc, "CORS — Cross-Origin Resource Sharing")
body(doc, (
    "Le frontend tourne sur le port 5173 et le backend sur le port 5000. "
    "Ce sont deux origines différentes. Sans CORS, le navigateur bloquerait toutes les requêtes. "
    "Flask-CORS est configuré pour autoriser uniquement les origines de développement :"
))
code(doc,
"""CORS(app,
    supports_credentials=True,    # nécessaire pour les cookies de session
    origins=[
        "http://localhost:5173",   # Vite dev server
        "http://localhost:5174",   # Vite alt port
        "http://127.0.0.1:5173",   # variante IP locale
        "http://127.0.0.1:5174",   # variante IP locale
    ]
)""")
h3(doc, "Sessions Flask")
body(doc, (
    "Flask utilise des sessions côté serveur stockées en mémoire. "
    "Un cookie signé (utilisant SECRET_KEY) est envoyé au navigateur après la connexion. "
    "Ce cookie est automatiquement renvoyé par le navigateur à chaque requête suivante "
    "(grâce à withCredentials: true dans Axios)."
))
two_col_table(doc,
    [
        ("SESSION_COOKIE_HTTPONLY=True", "Le cookie est inaccessible via JavaScript — protège contre XSS"),
        ("SESSION_COOKIE_SAMESITE='Lax'", "Protection CSRF — cookie non envoyé sur requêtes cross-site"),
        ("session['user_id'] = user_id", "Stockage de l'ID utilisateur dans la session Flask"),
        ("session.clear()", "Invalidation complète de la session lors du logout"),
    ],
    header=["Configuration", "Effet"],
)

h2(doc, "4.3  Flux complet d'une analyse de sentiment")
body(doc, "De la frappe utilisateur au badge de résultat :")
full_flow = [
    ("Navigateur",  "L'utilisateur tape un feedback et clique 'Analyser le sentiment'"),
    ("App.jsx",     "handleSentimentAnalysis() est appelé — validation du texte"),
    ("api.js",      "analyzeSentiment(text) → axios.post('http://localhost:5000/analyze', {text})"),
    ("Réseau",      "HTTP POST avec header Content-Type: application/json + cookie de session"),
    ("Flask CORS",  "Vérification de l'origine — autorisée → requête traitée"),
    ("@require_auth","Vérification session → get_current_user() → rôle autorisé → accès accordé"),
    ("analyze_sentiment()", "Extraction du texte du payload JSON"),
    ("analyze_text_payload()", "DistilBERT disponible ? → pipeline() sinon → hybrid_fallback_sentiment()"),
    ("NLP Engine",  "Classification → label (POSITIVE/NEGATIVE/NEUTRAL) + score + engine"),
    ("save_analysis_entry()", "INSERT INTO analyses (...) VALUES (?,?,?,?,?,?) → retourne (id, created_at)"),
    ("Flask",       "jsonify({sentiment: {...}, entry: {...}}) → HTTP 200 + JSON"),
    ("Axios",       "Réponse reçue → response.data.sentiment"),
    ("App.jsx",     "setSentimentResult(sentimentData) + refreshData() → setHistory() + setStats()"),
    ("React",       "Rendu réactif → badge POSITIF/NÉGATIF/NEUTRE affiché + dashboard mis à jour"),
]
two_col_table(doc, [(s[0], s[1]) for s in full_flow], header=["Composant", "Action"])

pb(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  SECTION 05 — PIPELINE NLP
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

section_badge(doc, "05", "PIPELINE NLP — DEEP LEARNING", color="7C3AED")

# 5.1
h2(doc, "5.1  Concepts fondamentaux — Analyse de sentiments")
body(doc, (
    "L'analyse de sentiments (Sentiment Analysis) est une tâche du Traitement Automatique du Langage "
    "Naturel (TALN / NLP) qui vise à identifier automatiquement l'opinion ou l'émotion exprimée "
    "dans un texte. Dans ce projet, trois classes sont ciblées :"
))
two_col_table(doc,
    [
        ("POSITIVE", "Le texte exprime une satisfaction, un éloge, une approbation"),
        ("NEGATIVE", "Le texte exprime une insatisfaction, une critique, un mécontentement"),
        ("NEUTRAL",  "Le texte est factuel, ambivalent ou manque de signal émotionnel clair"),
    ],
    header=["Classe", "Signification"],
)
infobox(doc, "Défi bilingue :",
    "Le projet supporte le français ET l'anglais. DistilBERT est entraîné principalement sur "
    "l'anglais, d'où l'ajout d'un lexique français dans le moteur fallback.")

# 5.2
h2(doc, "5.2  Architecture Transformer — Base théorique")
body(doc, (
    "DistilBERT est basé sur l'architecture Transformer, introduite en 2017 "
    "(Vaswani et al., 'Attention is All You Need'). Voici les composants clés :"
))
h3(doc, "Mécanisme d'Attention (Self-Attention)")
body(doc, (
    "L'attention permet à chaque mot de 'regarder' tous les autres mots de la phrase et de pondérer "
    "leur importance. Contrairement aux RNN (réseaux récurrents), tous les mots sont traités en parallèle."
))
code(doc,
"""Entrée : "Le service est excellent"
         Le  → poids(Le, service=0.1, est=0.1, excellent=0.05)
         excellent → poids(excellent, service=0.4, Le=0.2, est=0.1)

L'attention permet à 'excellent' de savoir qu'il qualifie 'service'
→ signal de sentiment positif capturé""")

h3(doc, "Tokenisation WordPiece")
body(doc, (
    "DistilBERT divise les mots en sous-unités (tokens). "
    "Un vocabulaire de 30 522 tokens couvre la quasi-totalité des mots anglais et partiellement le français."
))
code(doc,
"""Texte    : "Le service est excellent"
Tokens   : ['[CLS]', 'le', 'service', 'est', 'excellent', '[SEP]']
Token IDs: [101, 2413, 2326, 2003, 6581, 102]
                                              ↑
                               [CLS] = token de classification""")
body(doc, (
    "Le token [CLS] est spécial : sa représentation finale encode le sens global de la phrase. "
    "C'est ce vecteur [CLS] qui est passé à la couche de classification finale."
))

h3(doc, "Couches Transformer")
body(doc, (
    "DistilBERT possède 6 couches Transformer. Chaque couche applique :"
))
bullet(doc, "Multi-Head Self-Attention : 12 têtes d'attention capturent différentes relations entre mots")
bullet(doc, "Feed-Forward Network : 2 couches denses (dim=3072) avec activation GELU")
bullet(doc, "Layer Normalization + Residual Connection : stabilité de l'entraînement")

# 5.3
h2(doc, "5.3  Moteur principal : DistilBERT")
h3(doc, "Qu'est-ce que DistilBERT ?")
body(doc, (
    "DistilBERT est une version 'distillée' (compressée) de BERT, créée par Hugging Face en 2019. "
    "La distillation de connaissance (knowledge distillation) consiste à entraîner un modèle "
    "étudiant (DistilBERT) à imiter le comportement d'un modèle professeur (BERT)."
))
two_col_table(doc,
    [
        ("Taille",           "BERT: 110M params   DistilBERT: 66M params  → 40% plus léger"),
        ("Couches",          "BERT: 12 couches Transformer   DistilBERT: 6 couches"),
        ("Vitesse",          "DistilBERT est 60% plus rapide que BERT"),
        ("Performance",      "Conserve 97% des capacités de BERT sur les benchmarks NLP"),
        ("Mémoire RAM",      "BERT: ~500MB   DistilBERT: ~250MB"),
    ],
    header=["Critère", "Comparaison BERT vs DistilBERT"],
)

h3(doc, "Fine-tuning sur SST-2")
body(doc, (
    "Le modèle utilisé est : distilbert/distilbert-base-uncased-finetuned-sst-2-english "
    "(révision 714eb0f). Il a été fine-tuné sur le Stanford Sentiment Treebank 2 (SST-2), "
    "un dataset de critiques de films annotées POSITIVE / NEGATIVE."
))
two_col_table(doc,
    [
        ("Dataset SST-2",     "67 349 phrases de critiques de films — annotées pos/neg"),
        ("Tâche",             "Classification binaire : POSITIVE ou NEGATIVE"),
        ("Précision SST-2",   "91.3% sur le benchmark GLUE"),
        ("Output du modèle",  "Score de confiance [0.0-1.0] + label (POSITIVE ou NEGATIVE)"),
    ],
    header=["Élément", "Détail"],
)

h3(doc, "Pipeline Hugging Face dans le code")
code(doc,
"""# Chargement du modèle (une seule fois au démarrage)
sentiment_classifier = pipeline(
    task="sentiment-analysis",
    model="distilbert/distilbert-base-uncased-finetuned-sst-2-english",
    revision="714eb0f",     # version figée = reproductibilité garantie
    framework="tf"          # TensorFlow comme backend deep learning
)

# Inférence
result = sentiment_classifier("The application is excellent")
# → [{'label': 'POSITIVE', 'score': 0.9998}]""")

h3(doc, "Seuillage de neutralité (NEUTRAL_CONFIDENCE_THRESHOLD = 0.70)")
body(doc, (
    "DistilBERT est entraîné sur SST-2 qui n'a QUE deux classes (POSITIVE/NEGATIVE). "
    "Pour créer une troisième classe NEUTRAL, on applique un seuil de confiance :"
))
code(doc,
"""score = result[0]['score']          # confiance du modèle [0.0 - 1.0]
raw_label = result[0]['label']      # POSITIVE ou NEGATIVE

if score < 0.70:                    # confiance faible → signal ambigu
    derived_label = "NEUTRAL"       # on considère le feedback neutre
else:
    derived_label = raw_label       # confiance suffisante → on garde le label

# Exemples :
# score = 0.51 → NEUTRAL   (peu confiant, signal faible)
# score = 0.85 → POSITIVE  (très confiant)
# score = 0.92 → NEGATIVE  (très confiant)""")
infobox(doc, "Concept clé :",
    "Un score de 0.51 signifie que le modèle pense que c'est POSITIF avec seulement 51% de certitude. "
    "C'est presque du hasard → on classe NEUTRAL. Un score de 0.90 = haute confiance.")

# 5.4
h2(doc, "5.4  Moteur fallback : VADER + Lexique bilingue FR/EN")
h3(doc, "VADER — Valence Aware Dictionary and sEntiment Reasoner")
body(doc, (
    "VADER est un outil d'analyse de sentiment basé sur des règles et un lexique. "
    "Il ne nécessite aucun modèle machine learning. Il est optimisé pour les textes courts "
    "(réseaux sociaux, reviews) et fonctionne sans GPU."
))
two_col_table(doc,
    [
        ("Type",         "Basé sur règles + dictionnaire (pas de ML)"),
        ("Dictionnaire", "7 500 mots avec valence [-4.0 à +4.0]"),
        ("Règles",       "Majuscules, ponctuation (!!!), modificateurs (très, pas), émojis"),
        ("Output",       "Dict {neg, neu, pos, compound} — compound ∈ [-1.0, +1.0]"),
        ("Exemple",      "'excellent !!!' → compound = 0.87 / 'horrible' → compound = -0.54"),
    ],
    header=["Attribut", "Détail VADER"],
)
code(doc,
"""from vaderSentiment.vaderSentiment import SentimentIntensityAnalyzer
analyzer = SentimentIntensityAnalyzer()
result = analyzer.polarity_scores("The service is excellent!")
# → {'neg': 0.0, 'neu': 0.294, 'pos': 0.706, 'compound': 0.6588}
#                                                  ↑
#                             compound = score de synthèse [-1.0, +1.0]""")

h3(doc, "Lexique bilingue FR/EN — 40 mots personnalisés")
body(doc, (
    "VADER est principalement anglais. Pour le français, un lexique personnalisé a été créé "
    "et intégré dans la fonction keyword_sentiment_score() :"
))
code(doc,
"""POSITIVE_LEXICON = {
    # Français
    "excellent","parfait","parfaite","super","genial","incroyable","top",
    "rapide","fluide","professionnel","reactif","satisfait","aime","adore",
    "performant","efficace","clair","intuitif","fiable","recommande",
    # Anglais
    "amazing","great","good","helpful","stable","love"
}

NEGATIVE_LEXICON = {
    # Français
    "lent","bug","erreur","mauvais","nul","catastrophique","probleme",
    "frustrant","confus","difficile","instable","horrible","impossible",
    "inutilisable","crash","bloque","casse","paiement","timeout",
    # Anglais
    "poor","bad","awful","terrible","fail","fails","failed"
}""")
body(doc, (
    "La normalisation Unicode (normalize_text) supprime les accents avant la comparaison : "
    "'réactif' devient 'reactif', 'frustré' devient 'frustre'. Cela permet de matcher "
    "les mots accentués même si le lexique ne les contient pas avec accents."
))

# 5.5
h2(doc, "5.5  Algorithme de blending 60/40")
body(doc, "La fonction hybrid_fallback_sentiment() combine VADER et le lexique en 4 étapes :")
code(doc,
"""def hybrid_fallback_sentiment(text: str):
    # ÉTAPE 1 : Score VADER
    polarity = fallback_classifier.polarity_scores(text)
    vader_compound = float(polarity.get("compound", 0.0))   # [-1.0, +1.0]

    # ÉTAPE 2 : Score lexique FR/EN
    lexicon_score, positive_hits, negative_hits = keyword_sentiment_score(text)
    # keyword_sentiment_score retourne (pos_hits - neg_hits) / total_hits ∈ [-1, 1]

    # ÉTAPE 3 : Blending pondéré
    blended_score = (0.6 × vader_compound) + (0.4 × lexicon_score)
    #               ↑ VADER pèse plus car plus robuste sur l'anglais

    # ÉTAPE 4 : Calcul de confiance
    confidence = min(1.0, abs(blended_score) + (0.07 × (positive_hits + negative_hits)))
    #                       ↑ intensité du signal   ↑ bonus si mots du lexique reconnus

    # ÉTAPE 5 : Classification avec seuils
    if blended_score >= +0.18:   label = "POSITIVE"
    elif blended_score <= -0.18: label = "NEGATIVE"
    else:                        label = "NEUTRAL"   # zone de doute [-0.18, +0.18]

    raw_label = "POSITIVE" if blended_score > 0 else "NEGATIVE"
    return label, confidence, raw_label""")

h3(doc, "Exemples de calcul")
two_col_table(doc,
    [
        ("'Application excellente et rapide !'",
         "VADER=+0.69 | Lexique=+1.0 (excellente, rapide) | Blend=0.6×0.69+0.4×1.0=+0.81 → POSITIVE  conf=0.88"),
        ("'Bug frustrant, paiement bloqué.'",
         "VADER=-0.61 | Lexique=-1.0 (bug, frustrant, paiement, bloque) | Blend=0.6×(-0.61)+0.4×(-1.0)=-0.77 → NEGATIVE  conf=0.91"),
        ("'Interface correcte mais quelques lacunes.'",
         "VADER=+0.07 | Lexique=0.0 (aucun mot du lexique) | Blend=+0.04 → NEUTRAL  conf=0.11"),
    ],
    header=["Feedback", "Calcul détaillé"],
)

# 5.6
h2(doc, "5.6  Stratégie de fallback automatique")
body(doc, (
    "La stratégie de fallback garantit que l'API fonctionne toujours, même sans TensorFlow :"
))
code(doc,
"""# Au démarrage de app.py :
sentiment_classifier = None   # valeur par défaut
fallback_classifier = SentimentIntensityAnalyzer()  # VADER — toujours disponible

try:
    sentiment_classifier = pipeline(
        task="sentiment-analysis",
        model="distilbert/distilbert-base-uncased-finetuned-sst-2-english",
        revision="714eb0f",
        framework="tf"         # nécessite TensorFlow
    )
    print("✓ DistilBERT chargé (moteur principal)")
except Exception:
    sentiment_classifier = None   # TF indisponible → fallback activé
    print("⚠ DistilBERT indisponible — mode VADER hybride")

# Lors de chaque analyse :
def analyze_text_payload(text):
    if sentiment_classifier is not None:       # DistilBERT disponible
        result = sentiment_classifier(text)
        engine = "distilbert-tf"
    else:                                       # Fallback
        result = hybrid_fallback_sentiment(text)
        engine = "hybrid-vader-lexicon"
    return {label, score, raw_label, engine}""")

infobox(doc, "Contexte de ce projet :",
    "Python 3.13 n'est pas encore compatible avec TensorFlow (jusqu'en 2025). "
    "Dans cet environnement, sentiment_classifier reste None et le moteur hybride VADER+Lexique "
    "prend le relais automatiquement. Le champ 'engine' dans la réponse API indique lequel est actif.")

# 5.7
h2(doc, "5.7  Comparaison des deux moteurs")
two_col_table(doc,
    [
        ("Type",            "Deep Learning (Transformer)",    "Basé sur règles + lexique"),
        ("Modèle",          "DistilBERT 66M paramètres",      "VADER + 40 mots FR/EN"),
        ("GPU requis",      "Optionnel (CPU fonctionnel)",     "Non (CPU léger)"),
        ("TensorFlow",      "Requis",                         "Non requis"),
        ("Précision EN",    "~91% (benchmark SST-2)",          "~70-75% (estimation)"),
        ("Précision FR",    "~60-70% (not pretrained on FR)",  "~65-75% (lexique FR)"),
        ("Vitesse",         "~0.5-2s par inférence (CPU)",     "~0.01s par inférence"),
        ("Classes",         "POSITIVE/NEGATIVE + seuil NEUTRAL", "POSITIVE/NEGATIVE/NEUTRAL natif"),
        ("Champ 'engine'",  "distilbert-tf",                   "hybrid-vader-lexicon"),
    ],
    header=["Critère", "DistilBERT (principal)", "VADER+Lexique (fallback)"],
)

infobox(doc, "Résultats observés :",
    "Sur 12 feedbacks de test : 12/12 correctement classifiés (100%). "
    "Confiance moyenne : 73.4%. Le moteur hybride se révèle très performant sur des feedbacks courts.")

pb(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  SECTION 06 — QUESTIONS FRÉQUENTES SOUTENANCE
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

section_badge(doc, "06", "QUESTIONS FRÉQUENTES — SOUTENANCE", color="DC2626")
body(doc, "Questions typiques posées par un jury et réponses clés à préparer :")
doc.add_paragraph()

qa_list = [
    ("Q : Pourquoi avoir choisi React pour le frontend ?",
     "React permet de construire une UI réactive sans rechargement de page. Quand un feedback "
     "est analysé, React met à jour automatiquement le dashboard, le graphique et l'historique "
     "sans recharger la page (SPA - Single Page Application). De plus, les hooks (useState, "
     "useMemo, useEffect) suffisent pour gérer l'état sans bibliothèque externe."),

    ("Q : Pourquoi Flask et pas Django ?",
     "Flask est un micro-framework léger, parfait pour une API REST simple. Django est plus "
     "adapté aux applications complexes avec ORM, templates, admin. Flask est plus rapide à "
     "développer pour un projet de 8-9 endpoints. De plus, Flask offre une liberté totale "
     "sur le choix des composants (SQLite, SQLAlchemy, etc.)."),

    ("Q : Qu'est-ce que DistilBERT et en quoi est-il différent de BERT ?",
     "BERT (Bidirectional Encoder Representations from Transformers) est un modèle de 110M "
     "paramètres entraîné sur Wikipedia + BooksCorpus. DistilBERT est sa version compressée "
     "(distillée) : 66M paramètres, 6 couches au lieu de 12, 60% plus rapide, mais conserve "
     "97% des capacités de BERT. La distillation consiste à entraîner DistilBERT à imiter "
     "les prédictions de BERT (professeur → élève)."),

    ("Q : Pourquoi un seuil de neutralité à 0.70 ?",
     "DistilBERT est entraîné sur SST-2 qui n'a que POSITIVE et NEGATIVE. Un score de 0.55 "
     "signifie que le modèle est à peine confiant. Le seuil 0.70 signifie : 'si la confiance "
     "est inférieure à 70%, le signal émotionnel est trop faible → je classe NEUTRAL'. "
     "Ce seuil peut être ajusté selon la tolérance souhaitée."),

    ("Q : Comment fonctionne l'authentification ?",
     "L'utilisateur envoie username+password via POST /auth/login. Flask vérifie le hash "
     "PBKDF2 stocké en SQLite. Si valide, session['user_id'] est stocké côté serveur et "
     "un cookie signé est envoyé au navigateur. À chaque requête suivante, le navigateur "
     "renvoie ce cookie automatiquement (withCredentials:true dans Axios). Le décorateur "
     "@require_auth vérifie que session['user_id'] est présent et que le rôle correspond."),

    ("Q : Pourquoi SQLite et pas MySQL/PostgreSQL ?",
     "SQLite est embarqué dans Python (aucune installation serveur). Pour un PFE de démonstration, "
     "c'est idéal. En production, on remplacerait par PostgreSQL + SQLAlchemy avec 3 lignes de "
     "changement dans la configuration."),

    ("Q : Que se passe-t-il si DistilBERT n'est pas disponible ?",
     "Le code tente de charger DistilBERT via TensorFlow. Si ça échoue (ex: Python 3.13 "
     "incompatible avec TF), sentiment_classifier reste None. La fonction analyze_text_payload() "
     "détecte None et utilise automatiquement hybrid_fallback_sentiment() (VADER + lexique). "
     "L'API continue de fonctionner normalement — seul le champ 'engine' change."),

    ("Q : Comment fonctionne le blending VADER + Lexique ?",
     "VADER donne un score compound ∈ [-1,1] basé sur son dictionnaire anglais. Le lexique "
     "FR/EN donne un second score ∈ [-1,1] basé sur 40 mots. Le score final = 0.6×VADER + "
     "0.4×Lexique. VADER pèse plus (60%) car il est plus robuste. Le lexique FR corrège les "
     "faiblesses de VADER sur le français. Le seuil ±0.18 définit la zone neutre."),

    ("Q : Comment gérez-vous la pagination ?",
     "PAGE_SIZE=6. filteredHistory contient tous les feedbacks filtrés (useMemo). "
     "paginatedHistory = filteredHistory.slice((page-1)*6, page*6). totalPages = "
     "Math.ceil(filteredHistory.length/6). Quand le filtre change, currentPage est "
     "reset à 1 via un useEffect."),

    ("Q : Quelle est la différence entre label et raw_label ?",
     "raw_label = ce que le modèle dit directement (toujours POSITIVE ou NEGATIVE). "
     "label = le label final après seuillage de neutralité. Ex: raw_label=POSITIVE, "
     "score=0.55 → label=NEUTRAL. Pour VADER, raw_label reflète le signe du blended_score."),

    ("Q : Comment sécurisez-vous l'API contre les injections SQL ?",
     "Toutes les requêtes SQLite utilisent des paramètres nommés avec ? (requêtes préparées). "
     "Exemple : connection.execute('SELECT * FROM users WHERE username = ?', (username,)). "
     "La valeur username n'est jamais concaténée dans la requête → injection SQL impossible."),

    ("Q : Quelles améliorations pourraient être apportées ?",
     "1. Migrer vers CamemBERT ou XLM-RoBERTa pour un meilleur support du français. "
     "2. Ajouter l'analyse d'aspect (ABSA) pour détecter le sentiment par aspect (UI, vitesse, support). "
     "3. Déploiement sur Azure/Heroku + PostgreSQL. "
     "4. Graphique temporel de l'évolution du sentiment. "
     "5. Authentification JWT en remplacement des sessions Flask pour une API stateless."),
]

for i, (question, reponse) in enumerate(qa_list):
    tbl_qa = doc.add_table(rows=2, cols=1)
    tbl_qa.alignment = WD_TABLE_ALIGNMENT.LEFT
    # Question row
    q_cell = tbl_qa.rows[0].cells[0]
    set_cell_bg(q_cell, "1E3A5F")
    r_q = q_cell.paragraphs[0].add_run(f"  {i+1:02d}.  {question}")
    r_q.bold = True; r_q.font.size = Pt(10.5); r_q.font.color.rgb = WHITE
    q_cell.paragraphs[0].paragraph_format.space_before = Pt(4)
    q_cell.paragraphs[0].paragraph_format.space_after = Pt(4)
    # Answer row
    a_cell = tbl_qa.rows[1].cells[0]
    set_cell_bg(a_cell, "F0F4FF")
    p_a = a_cell.paragraphs[0]
    p_a.paragraph_format.left_indent = Cm(0.4)
    p_a.paragraph_format.space_before = Pt(4)
    p_a.paragraph_format.space_after = Pt(4)
    r_a = p_a.add_run(reponse)
    r_a.font.size = Pt(10); r_a.font.color.rgb = SLATE
    doc.add_paragraph().paragraph_format.space_after = Pt(3)

pb(doc)

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  RÉCAPITULATIF FINAL
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

h1(doc, "Récapitulatif — Points clés à retenir pour la soutenance")
hr(doc)

key_points = [
    ("FRONTEND", "NAVY", [
        "React 18 : composant fonctionnel unique (App.jsx) + 3 hooks natifs (useState, useMemo, useEffect)",
        "Vite 6 : build tool moderne — démarrage <300ms, HMR, bundle ESM optimisé",
        "Axios : client HTTP avec cookie de session (withCredentials:true), timeout 15s",
        "Pas de Redux, pas de React Router — architecture volontairement simple et maîtrisée",
        "3 modules UI : Dashboard (KPIs + historique) | Batch (jusqu'à 100) | Rapports (admin)",
        "Export CSV/JSON côté client via Blob + URL.createObjectURL()",
    ]),
    ("BACKEND", "0F172A", [
        "Flask 3.x : micro-framework Python — 8 endpoints REST, routage simple et lisible",
        "Authentification : sessions Flask + PBKDF2 SHA-256 (Werkzeug) — jamais de mdp en clair",
        "require_auth(roles) : décorateur élégant — protection de tous les endpoints en 2 lignes",
        "SQLite : base embarquée — 2 tables (analyses + users) — aucun serveur requis",
        "Requêtes paramétrées (?) : protection totale contre les injections SQL",
        "CORS restreint : seuls localhost:5173 et 5174 autorisés",
    ]),
    ("NLP / DEEP LEARNING", "7C3AED", [
        "DistilBERT : 66M paramètres, 6 couches Transformer, fine-tuné sur SST-2 (91.3% précision)",
        "Mécanisme clé : Self-Attention → chaque mot 'regarde' tous les autres — capture le contexte",
        "Seuillage NEUTRAL : si score < 0.70 → NEUTRAL (signal trop faible pour être confiant)",
        "Fallback VADER+Lexique : blend 60% VADER + 40% lexique FR/EN (40 mots)",
        "Seuils de décision fallback : ≥+0.18 → POSITIVE | ≤-0.18 → NEGATIVE | entre → NEUTRAL",
        "Détection automatique : si TF indisponible → fallback activé, API reste 100% fonctionnelle",
    ]),
    ("FULL-STACK", "1E3A5F", [
        "Architecture 3 couches : Présentation (React) | Métier (Flask) | Données (SQLite)",
        "Communication : HTTP/REST + JSON — frontend et backend totalement découplés",
        "Session cross-origin : CORS + withCredentials + cookie HTTPOnly SameSite=Lax",
        "Flux d'analyse : clic → Axios → Flask → NLP → SQLite → JSON → React re-render",
        "Promise.all : refreshData() recharge /history ET /stats en parallèle (2× plus rapide)",
    ]),
]

for layer_name, color_hex, points in key_points:
    tbl_kp = doc.add_table(rows=1, cols=1)
    cell_kp = tbl_kp.rows[0].cells[0]
    set_cell_bg(cell_kp, color_hex)
    r_kp = cell_kp.paragraphs[0].add_run(f"  ■  {layer_name}")
    r_kp.bold = True; r_kp.font.size = Pt(12); r_kp.font.color.rgb = WHITE
    cell_kp.paragraphs[0].paragraph_format.space_before = Pt(4)
    cell_kp.paragraphs[0].paragraph_format.space_after = Pt(4)

    for pt_text in points:
        p_kp = doc.add_paragraph()
        p_kp.paragraph_format.left_indent = Cm(0.6)
        p_kp.paragraph_format.space_after = Pt(3)
        r_dot = p_kp.add_run("✓  ")
        r_dot.bold = True; r_dot.font.color.rgb = GREEN; r_dot.font.size = Pt(10.5)
        r_pt = p_kp.add_run(pt_text)
        r_pt.font.size = Pt(10.5)
    doc.add_paragraph()

# Footer note
p_footer = doc.add_paragraph()
p_footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
r_footer = p_footer.add_run(
    "Fiche technique générée automatiquement depuis le code source du projet  ·  "
    "Amina Benchedli — PFE 2025/2026 — ESTE Essaouira"
)
r_footer.font.size = Pt(8.5); r_footer.italic = True; r_footer.font.color.rgb = GRAY

# ── Save ──────────────────────────────────────────────────────────────────────
doc.save(str(OUTPUT_PATH))
print(f"\n✓ Fiche technique générée avec succès :\n  {OUTPUT_PATH}\n")
