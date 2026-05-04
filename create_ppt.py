from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

# Couleurs thème sombre/marron
BG_DARK    = RGBColor(0x1a, 0x0f, 0x0a)
BG_CARD    = RGBColor(0x3d, 0x25, 0x16)
GOLD       = RGBColor(0xc8, 0x86, 0x0a)
TEXT_LIGHT = RGBColor(0xe8, 0xd5, 0xb7)
ACCENT     = RGBColor(0x8b, 0x45, 0x13)
MUTED      = RGBColor(0xa0, 0x80, 0x60)
WHITE      = RGBColor(0xff, 0xff, 0xff)

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)

def set_bg(slide, color=BG_DARK):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_rect(slide, l, t, w, h, color):
    shape = slide.shapes.add_shape(1, Inches(l), Inches(t), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

def add_text(slide, text, l, t, w, h, size=18, bold=False, color=TEXT_LIGHT,
             align=PP_ALIGN.LEFT, italic=False):
    txb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf  = txb.text_frame
    tf.word_wrap = True
    p   = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size  = Pt(size)
    run.font.bold  = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txb

def add_paragraph(tf, text, size=14, bold=False, color=TEXT_LIGHT,
                  align=PP_ALIGN.LEFT, italic=False, bullet=False):
    p   = tf.add_paragraph()
    p.alignment = align
    if bullet:
        p.level = 1
    run = p.add_run()
    run.text = ("• " if bullet else "") + text
    run.font.size  = Pt(size)
    run.font.bold  = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return p

def gold_bar(slide, t=1.15, h=0.05):
    add_rect(slide, 0, t, 13.33, h, GOLD)

def slide_header(slide, title, subtitle=""):
    add_rect(slide, 0, 0, 13.33, 1.15, BG_CARD)
    gold_bar(slide)
    add_text(slide, "HistoryHub", 0.3, 0.08, 4, 0.5, size=13, color=GOLD)
    add_text(slide, title, 0.3, 0.38, 12, 0.65, size=26, bold=True, color=WHITE)
    if subtitle:
        add_text(slide, subtitle, 0.3, 0.85, 12, 0.35, size=13, color=MUTED, italic=True)

# ─────────────────────────────────────────────
# SLIDE 1 — Titre
# ─────────────────────────────────────────────
sl = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(sl)
add_rect(sl, 0, 0, 13.33, 7.5, BG_DARK)
add_rect(sl, 0, 2.6, 13.33, 2.5, BG_CARD)
add_rect(sl, 0, 2.58, 13.33, 0.06, GOLD)
add_rect(sl, 0, 5.06, 13.33, 0.06, GOLD)

add_text(sl, "HistoryHub", 0, 0.6, 13.33, 1.2, size=52, bold=True,
         color=GOLD, align=PP_ALIGN.CENTER)
add_text(sl, "Musée Virtuel d'Histoire Contemporaine", 0, 1.7, 13.33, 0.7,
         size=20, color=TEXT_LIGHT, align=PP_ALIGN.CENTER, italic=True)
add_text(sl, "Présentation de Soutenance — Projet Web HTML/CSS",
         0, 2.85, 13.33, 0.6, size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(sl, "Archives numériques • Frises chronologiques • Médias interactifs",
         0, 3.55, 13.33, 0.5, size=14, color=MUTED, align=PP_ALIGN.CENTER, italic=True)
add_text(sl, "2024 – 2025", 0, 6.7, 13.33, 0.5, size=13, color=MUTED, align=PP_ALIGN.CENTER)

# ─────────────────────────────────────────────
# SLIDE 2 — Sommaire
# ─────────────────────────────────────────────
sl = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(sl)
slide_header(sl, "Sommaire")

items_g = [
    ("01", "Introduction"),
    ("02", "Présentation des pages"),
    ("03", "Objectifs du projet"),
    ("04", "Structure HTML — Fondations"),
]
items_d = [
    ("05", "Navigation, Médias & Formulaires"),
    ("06", "Tableaux & Listes"),
    ("07", "CSS — Thème & Sélecteurs"),
    ("08", "Conclusion & Annexe"),
]

for i, (num, label) in enumerate(items_g):
    y = 1.5 + i * 1.1
    add_rect(sl, 0.4, y, 0.7, 0.7, ACCENT)
    add_text(sl, num, 0.4, y+0.05, 0.7, 0.6, size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(sl, label, 1.25, y+0.1, 5.5, 0.55, size=16, color=TEXT_LIGHT)

for i, (num, label) in enumerate(items_d):
    y = 1.5 + i * 1.1
    add_rect(sl, 6.9, y, 0.7, 0.7, GOLD)
    add_text(sl, num, 6.9, y+0.05, 0.7, 0.6, size=18, bold=True, color=BG_DARK, align=PP_ALIGN.CENTER)
    add_text(sl, label, 7.75, y+0.1, 5.2, 0.55, size=16, color=TEXT_LIGHT)

# ─────────────────────────────────────────────
# SLIDE 3 — Introduction
# ─────────────────────────────────────────────
sl = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(sl)
slide_header(sl, "Introduction", "Présentation générale du projet")

add_rect(sl, 0.4, 1.4, 5.9, 5.5, BG_CARD)
add_rect(sl, 0.4, 1.4, 0.08, 5.5, GOLD)

txb = sl.shapes.add_textbox(Inches(0.7), Inches(1.55), Inches(5.4), Inches(5.2))
tf  = txb.text_frame; tf.word_wrap = True
add_paragraph(tf, "Qu'est-ce que HistoryHub ?", size=17, bold=True, color=GOLD)
add_paragraph(tf, "HistoryHub est un musée virtuel dédié à la préservation et à la diffusion de l'histoire contemporaine sous forme numérique.", size=13, color=TEXT_LIGHT)
add_paragraph(tf, "", size=8)
add_paragraph(tf, "Concept", size=15, bold=True, color=ACCENT)
add_paragraph(tf, "Archives numériques interactives", size=13, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "Frises chronologiques du XXe siècle", size=13, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "Médiathèque : audio, vidéo, images", size=13, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "Formulaires de don et d'inscription", size=13, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "Bibliographie académique", size=13, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "", size=8)
add_paragraph(tf, "Technologies utilisées", size=15, bold=True, color=ACCENT)
add_paragraph(tf, "HTML5 sémantique + CSS3 avec variables et sélecteurs avancés", size=13, color=TEXT_LIGHT)

add_rect(sl, 6.8, 1.4, 6.1, 5.5, BG_CARD)
add_rect(sl, 6.8, 1.4, 0.08, 5.5, ACCENT)

txb2 = sl.shapes.add_textbox(Inches(7.1), Inches(1.55), Inches(5.6), Inches(5.2))
tf2  = txb2.text_frame; tf2.word_wrap = True
add_paragraph(tf2, "Structure du projet", size=17, bold=True, color=GOLD)
add_paragraph(tf2, "", size=6)
add_paragraph(tf2, "📄  index.html", size=15, bold=True, color=WHITE)
add_paragraph(tf2, "Page 1 — Hall d'Entrée", size=13, color=MUTED, italic=True)
add_paragraph(tf2, "", size=6)
add_paragraph(tf2, "📄  archives.html", size=15, bold=True, color=WHITE)
add_paragraph(tf2, "Page 2 — Archives & Bibliographie", size=13, color=MUTED, italic=True)
add_paragraph(tf2, "", size=6)
add_paragraph(tf2, "🎨  style.css", size=15, bold=True, color=WHITE)
add_paragraph(tf2, "Feuille de style commune aux 2 pages", size=13, color=MUTED, italic=True)
add_paragraph(tf2, "", size=8)
add_paragraph(tf2, "Total : 384 lignes de code", size=14, bold=True, color=GOLD)
add_paragraph(tf2, "Thème : Sombre & Marron doré", size=13, color=TEXT_LIGHT)

# ─────────────────────────────────────────────
# SLIDE 4 — Page 1
# ─────────────────────────────────────────────
sl = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(sl)
slide_header(sl, "Page 1 — index.html", "Hall d'Entrée, Chronologie, Guide Audio, Contact")

sections = [
    ("Hall d'Entrée", GOLD,   "Section d'accueil avec image, texte de bienvenue\net note du conservateur (aside)"),
    ("Chronologie",   ACCENT, "Liste ordonnée <ol> des événements majeurs\ndu XXe siècle + tableau avec colspan/rowspan"),
    ("Guide Audio",   GOLD,   "Lecteur <audio>, lecteur <video> avec poster,\niframe Google Maps intégrée"),
    ("Contact",       ACCENT, "Formulaire complet : text, email, password,\nnumber, date, select, textarea, submit, reset"),
]

for i, (titre, col, desc) in enumerate(sections):
    col_x = 0.3 + i * 3.2
    add_rect(sl, col_x, 1.4, 3.0, 5.5, BG_CARD)
    add_rect(sl, col_x, 1.4, 3.0, 0.55, col)
    add_text(sl, titre, col_x+0.1, 1.42, 2.8, 0.5, size=14, bold=True,
             color=BG_DARK if col == GOLD else WHITE, align=PP_ALIGN.CENTER)
    add_text(sl, desc, col_x+0.15, 2.1, 2.7, 4.5, size=12, color=TEXT_LIGHT)

# ─────────────────────────────────────────────
# SLIDE 5 — Page 2
# ─────────────────────────────────────────────
sl = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(sl)
slide_header(sl, "Page 2 — archives.html", "Archives, Formulaire de Don, Bibliographie")

sections2 = [
    ("Analyse d'Archives", GOLD,   "2 figures avec <figcaption>\nImages historiques légendées\nTableau formats avec double en-tête\niframe Archives Nationales"),
    ("Formulaire de Don",  ACCENT, "Formulaire complet de donation\ntext, email, password, number, date\nselect avec options, textarea\nValidation : required, pattern, minlength"),
    ("Bibliographie",      GOLD,   "Liste <ul class='biblio'> stylée\nListe <ol> ressources numériques\nLiens externes UNESCO (target=_blank)\nAudio conférence + vidéo documentaire"),
]

for i, (titre, col, desc) in enumerate(sections2):
    col_x = 0.3 + i * 4.3
    add_rect(sl, col_x, 1.4, 4.1, 5.5, BG_CARD)
    add_rect(sl, col_x, 1.4, 4.1, 0.55, col)
    add_text(sl, titre, col_x+0.1, 1.42, 3.9, 0.5, size=15, bold=True,
             color=BG_DARK if col == GOLD else WHITE, align=PP_ALIGN.CENTER)
    add_text(sl, desc, col_x+0.2, 2.1, 3.7, 4.5, size=12.5, color=TEXT_LIGHT)

# ─────────────────────────────────────────────
# SLIDE 6 — Objectifs
# ─────────────────────────────────────────────
sl = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(sl)
slide_header(sl, "Objectifs du Projet", "Notions maîtrisées et validées")

objectifs = [
    (GOLD,   "1. Fondations HTML5",       "DOCTYPE, html, head, body, meta charset/viewport, link CSS"),
    (ACCENT, "2. Hiérarchie & Texte",     "h1→h6, p, br, hr — sémantique : strong, em, mark, b, i, small"),
    (GOLD,   "3. Navigation & Liens",     "Ancres internes (#id), pages, mailto:, tel:, target=_blank + sécurité"),
    (ACCENT, "4. Médias",                 "img + alt, audio + source, video + poster, iframe + title"),
    (GOLD,   "5. Listes & Tableaux",      "ol, ul — thead/tbody/tfoot — colspan et rowspan"),
    (ACCENT, "6. Formulaires",            "text, email, password, number, date, select, textarea — required, pattern"),
    (GOLD,   "7. Sémantique HTML5",       "header, nav, main, section, article, aside, footer"),
    (ACCENT, "8. CSS & Sélecteurs",       "Variables :root, sélecteurs id/class/descendant/attribut/pseudo-classes"),
]

for i, (col, titre, desc) in enumerate(objectifs):
    row, col_n = divmod(i, 2)
    x = 0.3 + col_n * 6.5
    y = 1.4 + row * 1.45
    add_rect(sl, x, y, 6.1, 1.3, BG_CARD)
    add_rect(sl, x, y, 0.08, 1.3, col)
    add_text(sl, titre, x+0.25, y+0.08, 5.7, 0.45, size=13, bold=True, color=col)
    add_text(sl, desc,  x+0.25, y+0.52, 5.7, 0.7,  size=11, color=TEXT_LIGHT)

# ─────────────────────────────────────────────
# SLIDE 7 — Structure HTML Fondations
# ─────────────────────────────────────────────
sl = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(sl)
slide_header(sl, "Structure HTML — Fondations", "La base de chaque page")

add_rect(sl, 0.3, 1.4, 6.2, 5.6, BG_CARD)
add_text(sl, "Code", 0.3, 1.4, 6.2, 0.5, size=14, bold=True, color=GOLD, align=PP_ALIGN.CENTER)

code = [
    "<!DOCTYPE html>",
    '<html lang="fr">',
    "<head>",
    '  <meta charset="UTF-8">',
    '  <meta name="viewport"',
    '    content="width=device-width,',
    '             initial-scale=1.0">',
    "  <title>HistoryHub</title>",
    '  <link rel="stylesheet"',
    '        href="style.css">',
    "</head>",
    "<body>",
    "  <header> ... </header>",
    "  <nav> ... </nav>",
    "  <main> ... </main>",
    "  <footer> ... </footer>",
    "</body>",
    "</html>",
]
txb = sl.shapes.add_textbox(Inches(0.45), Inches(1.95), Inches(5.9), Inches(4.8))
tf = txb.text_frame; tf.word_wrap = False
for line in code:
    p = tf.add_paragraph()
    r = p.add_run(); r.text = line
    r.font.size = Pt(11)
    r.font.color.rgb = RGBColor(0xc8, 0xd4, 0xe0)
    r.font.name = "Courier New"

add_rect(sl, 6.9, 1.4, 6.0, 5.6, BG_CARD)
add_rect(sl, 6.9, 1.4, 0.08, 5.6, GOLD)
txb2 = sl.shapes.add_textbox(Inches(7.2), Inches(1.5), Inches(5.5), Inches(5.4))
tf2  = txb2.text_frame; tf2.word_wrap = True
add_paragraph(tf2, "Explication ligne par ligne", size=15, bold=True, color=GOLD)
add_paragraph(tf2, "", size=6)
add_paragraph(tf2, "<!DOCTYPE html>", size=12, bold=True, color=WHITE)
add_paragraph(tf2, "Déclare la version HTML5 au navigateur.", size=11, color=TEXT_LIGHT)
add_paragraph(tf2, "", size=5)
add_paragraph(tf2, 'lang="fr"', size=12, bold=True, color=WHITE)
add_paragraph(tf2, "Indique la langue pour le référencement et les lecteurs d'écran.", size=11, color=TEXT_LIGHT)
add_paragraph(tf2, "", size=5)
add_paragraph(tf2, "meta charset=UTF-8", size=12, bold=True, color=WHITE)
add_paragraph(tf2, "Permet d'afficher les accents et caractères spéciaux.", size=11, color=TEXT_LIGHT)
add_paragraph(tf2, "", size=5)
add_paragraph(tf2, "meta viewport", size=12, bold=True, color=WHITE)
add_paragraph(tf2, "Rend la page responsive sur mobile.", size=11, color=TEXT_LIGHT)
add_paragraph(tf2, "", size=5)
add_paragraph(tf2, "<link rel='stylesheet'>", size=12, bold=True, color=WHITE)
add_paragraph(tf2, "Relie le fichier CSS externe style.css à la page HTML.", size=11, color=TEXT_LIGHT)
add_paragraph(tf2, "", size=5)
add_paragraph(tf2, "header / nav / main / footer", size=12, bold=True, color=WHITE)
add_paragraph(tf2, "Balises sémantiques HTML5 qui structurent la page logiquement.", size=11, color=TEXT_LIGHT)

# ─────────────────────────────────────────────
# SLIDE 8 — Navigation & Liens
# ─────────────────────────────────────────────
sl = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(sl)
slide_header(sl, "Navigation & Liens", "Les 4 types de liens utilisés")

types_liens = [
    (GOLD,   "Lien interne (ancre)",
     'href="#chronologie"',
     "Fait défiler la page jusqu'à l'élément avec id='chronologie'. Ne recharge pas la page."),
    (ACCENT, "Lien entre pages",
     'href="archives.html"',
     "Navigue vers la deuxième page du site. Lien relatif dans le même dossier."),
    (GOLD,   "Lien email",
     'href="mailto:contact@historyhub.fr"',
     "Ouvre le client mail de l'utilisateur avec l'adresse pré-remplie."),
    (ACCENT, "Lien externe sécurisé",
     'href="https://unesco.org" target="_blank" rel="noopener noreferrer"',
     "Ouvre dans un nouvel onglet. rel='noopener noreferrer' est obligatoire pour la sécurité."),
]

for i, (col, titre, code, expl) in enumerate(types_liens):
    x = 0.3 + (i % 2) * 6.4
    y = 1.4 + (i // 2) * 2.9
    add_rect(sl, x, y, 6.0, 2.7, BG_CARD)
    add_rect(sl, x, y, 6.0, 0.45, col)
    add_text(sl, titre, x+0.15, y+0.05, 5.7, 0.38, size=13, bold=True,
             color=BG_DARK if col == GOLD else WHITE)
    txb = sl.shapes.add_textbox(Inches(x+0.15), Inches(y+0.55), Inches(5.7), Inches(0.55))
    tf  = txb.text_frame
    p   = tf.paragraphs[0]
    r   = p.add_run(); r.text = code
    r.font.size = Pt(10); r.font.name = "Courier New"
    r.font.color.rgb = RGBColor(0xc8, 0xd4, 0xe0)
    add_text(sl, expl, x+0.15, y+1.15, 5.7, 1.4, size=12, color=TEXT_LIGHT)

# ─────────────────────────────────────────────
# SLIDE 9 — Médias
# ─────────────────────────────────────────────
sl = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(sl)
slide_header(sl, "Médias & Contenus Embarqués", "audio, video, iframe, img")

medias = [
    (GOLD, "Image <img>",
     '<img src="archive1.jpg"\n     alt="Traité de Versailles 1919">',
     "src = chemin du fichier.\nalt = texte alternatif obligatoire pour l'accessibilité. Affiché si l'image ne charge pas."),
    (ACCENT, "Audio <audio>",
     '<audio controls>\n  <source src="guide.mp3"\n    type="audio/mpeg">\n</audio>',
     "controls affiche les boutons play/pause/volume.\n<source> spécifie le fichier et son format MIME.\nTexte entre balises = message de secours."),
    (GOLD, "Vidéo <video>",
     '<video controls width="100%"\n  height="200"\n  poster="vignette.jpg">\n  <source src="doc.mp4"\n    type="video/mp4">\n</video>',
     "poster = image miniature avant lecture.\nwidth='100%' = responsive.\nMême principe de <source> et fallback."),
    (ACCENT, "Iframe <iframe>",
     '<iframe src="maps.google.com/..."\n  height="250"\n  loading="lazy"\n  title="Carte Louvre">\n</iframe>',
     "Embarque un contenu externe (Google Maps).\nloading='lazy' = chargement différé.\ntitle obligatoire pour l'accessibilité."),
]

for i, (col, titre, code, expl) in enumerate(medias):
    x = 0.3 + (i % 2) * 6.4
    y = 1.4 + (i // 2) * 2.9
    add_rect(sl, x, y, 6.0, 2.7, BG_CARD)
    add_rect(sl, x, y, 6.0, 0.45, col)
    add_text(sl, titre, x+0.15, y+0.05, 5.7, 0.38, size=13, bold=True,
             color=BG_DARK if col == GOLD else WHITE)
    txb = sl.shapes.add_textbox(Inches(x+0.15), Inches(y+0.5), Inches(2.6), Inches(1.5))
    tf  = txb.text_frame; tf.word_wrap = False
    for line in code.split("\n"):
        p = tf.add_paragraph()
        r = p.add_run(); r.text = line
        r.font.size = Pt(9); r.font.name = "Courier New"
        r.font.color.rgb = RGBColor(0xc8, 0xd4, 0xe0)
    add_text(sl, expl, x+2.95, y+0.55, 2.85, 2.0, size=11, color=TEXT_LIGHT)

# ─────────────────────────────────────────────
# SLIDE 10 — Tableaux
# ─────────────────────────────────────────────
sl = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(sl)
slide_header(sl, "Tableaux HTML", "thead, tbody, tfoot — colspan & rowspan")

add_rect(sl, 0.3, 1.4, 6.2, 5.6, BG_CARD)
add_text(sl, "Code du tableau", 0.3, 1.4, 6.2, 0.45, size=13, bold=True,
         color=GOLD, align=PP_ALIGN.CENTER)

code_table = [
    "<table>",
    "  <thead>",
    '    <tr>',
    '      <th colspan="2">Conflit</th>',
    "      <th>Durée</th>",
    "      <th>Victimes</th>",
    "    </tr>",
    "  </thead>",
    "  <tbody>",
    "    <tr>",
    '      <td rowspan="2">',
    "        Guerres Mondiales",
    "      </td>",
    "      <td>1ère GM</td>",
    "      <td>4 ans</td>",
    "      <td>17M</td>",
    "    </tr>",
    "    <tr>",
    "      <td>2ème GM</td>",
    "      <td>6 ans</td><td>70M</td>",
    "    </tr>",
    "  </tbody>",
    "  <tfoot>",
    '    <tr><td colspan="4">',
    "      Source UNESCO",
    "    </td></tr>",
    "  </tfoot>",
    "</table>",
]

txb = sl.shapes.add_textbox(Inches(0.45), Inches(1.9), Inches(5.9), Inches(4.9))
tf = txb.text_frame; tf.word_wrap = False
for line in code_table:
    p = tf.add_paragraph()
    r = p.add_run(); r.text = line
    r.font.size = Pt(10); r.font.name = "Courier New"
    r.font.color.rgb = RGBColor(0xc8, 0xd4, 0xe0)

add_rect(sl, 6.8, 1.4, 6.1, 5.6, BG_CARD)
add_rect(sl, 6.8, 1.4, 0.08, 5.6, GOLD)
txb2 = sl.shapes.add_textbox(Inches(7.1), Inches(1.5), Inches(5.6), Inches(5.4))
tf2  = txb2.text_frame; tf2.word_wrap = True
add_paragraph(tf2, "Explication", size=15, bold=True, color=GOLD)
add_paragraph(tf2, "", size=6)
add_paragraph(tf2, "<thead>", size=13, bold=True, color=WHITE)
add_paragraph(tf2, "En-tête du tableau. Les cellules sont des <th> (header) — en gras par défaut.", size=11, color=TEXT_LIGHT)
add_paragraph(tf2, "", size=5)
add_paragraph(tf2, "<tbody>", size=13, bold=True, color=WHITE)
add_paragraph(tf2, "Corps du tableau. Les cellules sont des <td> (data).", size=11, color=TEXT_LIGHT)
add_paragraph(tf2, "", size=5)
add_paragraph(tf2, "<tfoot>", size=13, bold=True, color=WHITE)
add_paragraph(tf2, "Pied du tableau. Ici la source des données. Stylé en doré dans mon CSS.", size=11, color=TEXT_LIGHT)
add_paragraph(tf2, "", size=5)
add_paragraph(tf2, 'colspan="2"', size=13, bold=True, color=WHITE)
add_paragraph(tf2, "La cellule Conflit s'étend sur 2 colonnes horizontalement.", size=11, color=TEXT_LIGHT)
add_paragraph(tf2, "", size=5)
add_paragraph(tf2, 'rowspan="2"', size=13, bold=True, color=WHITE)
add_paragraph(tf2, "La cellule Guerres Mondiales s'étend sur 2 lignes verticalement. Elle regroupe la 1ère et 2ème GM sous une même étiquette.", size=11, color=TEXT_LIGHT)
add_paragraph(tf2, "", size=5)
add_paragraph(tf2, "border-collapse: collapse", size=13, bold=True, color=WHITE)
add_paragraph(tf2, "En CSS : fusionne les bordures adjacentes pour éviter les doubles traits.", size=11, color=TEXT_LIGHT)

# ─────────────────────────────────────────────
# SLIDE 11 — Formulaires
# ─────────────────────────────────────────────
sl = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(sl)
slide_header(sl, "Formulaires HTML", "Validation, accessibilité, types d'entrées")

champs = [
    (GOLD,   "text + pattern",    'type="text" required\npattern="[A-Za-zÀ-ÿ ]{2,50}"',        "Lettres uniquement, 2 à 50 caractères.\nExpression régulière pour la validation."),
    (ACCENT, "email",             'type="email" required',                                       "Valide automatiquement le format\nadresse@domaine.ext"),
    (GOLD,   "password",          'type="password"\nminlength="8" required',                    "Masque les caractères saisis.\nMinimum 8 caractères imposé."),
    (ACCENT, "number",            'type="number"\nmin="1" max="100000"',                        "Clavier numérique sur mobile.\nLimite min et max définies."),
    (GOLD,   "date",              'type="date"',                                                 "Affiche un sélecteur de date\nnatif selon le navigateur."),
    (ACCENT, "label + for",       '<label for="nom">Nom</label>\n<input id="nom">',             "for correspond à l'id de l'input.\nClic sur label = focus sur champ.\nAccessibilité obligatoire."),
    (GOLD,   "select + option",   '<select id="periode">\n  <option value="20e">XXe</option>\n</select>', "Liste déroulante. Chaque option\na une valeur (value) envoyée\nau serveur."),
    (ACCENT, "textarea",          '<textarea rows="3"\n  placeholder="..."></textarea>',        "Zone de texte multiligne.\nrows définit la hauteur initiale."),
]

for i, (col, titre, code, expl) in enumerate(champs):
    x = 0.2 + (i % 4) * 3.22
    y = 1.4 + (i // 4) * 3.0
    add_rect(sl, x, y, 3.0, 2.8, BG_CARD)
    add_rect(sl, x, y, 3.0, 0.42, col)
    add_text(sl, titre, x+0.1, y+0.04, 2.8, 0.36, size=11, bold=True,
             color=BG_DARK if col == GOLD else WHITE, align=PP_ALIGN.CENTER)
    txb = sl.shapes.add_textbox(Inches(x+0.1), Inches(y+0.48), Inches(2.8), Inches(1.1))
    tf  = txb.text_frame; tf.word_wrap = False
    for line in code.split("\n"):
        p = tf.add_paragraph()
        r = p.add_run(); r.text = line
        r.font.size = Pt(9); r.font.name = "Courier New"
        r.font.color.rgb = RGBColor(0xc8, 0xd4, 0xe0)
    add_text(sl, expl, x+0.1, y+1.65, 2.8, 1.05, size=10, color=MUTED)

# ─────────────────────────────────────────────
# SLIDE 12 — CSS
# ─────────────────────────────────────────────
sl = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(sl)
slide_header(sl, "CSS — Thème & Sélecteurs", "Variables, sélecteurs avancés, pseudo-classes")

selecteurs = [
    (GOLD,   ":root { --gold: #c8860a }",       "Variables CSS globales.\nvar(--gold) appelée partout dans le CSS."),
    (ACCENT, "* { box-sizing: border-box }",     "Sélecteur universel.\nReset de tous les éléments."),
    (GOLD,   "nav a { ... }",                    "Sélecteur descendant.\nCible les <a> dans <nav> uniquement."),
    (ACCENT, "nav a:hover { background: ... }",  "Pseudo-classe d'état.\nStyle quand la souris survole."),
    (GOLD,   "tbody tr:nth-child(even) { ... }", "Pseudo-classe structurelle.\nColore une ligne sur deux (zébré)."),
    (ACCENT, 'button[type="submit"] { ... }',    "Sélecteur d'attribut.\nCible le bouton submit spécifiquement."),
    (GOLD,   "#hero { text-align: center }",     "Sélecteur d'ID (#).\nCible un élément unique de la page."),
    (ACCENT, ".card { border-radius: 8px }",     "Sélecteur de classe (.).\nRéutilisable sur plusieurs éléments."),
]

for i, (col, code, expl) in enumerate(selecteurs):
    x = 0.2 + (i % 4) * 3.22
    y = 1.4 + (i // 4) * 3.0
    add_rect(sl, x, y, 3.0, 2.8, BG_CARD)
    add_rect(sl, x, y, 0.07, 2.8, col)
    txb = sl.shapes.add_textbox(Inches(x+0.18), Inches(y+0.15), Inches(2.7), Inches(0.9))
    tf  = txb.text_frame; tf.word_wrap = True
    p   = tf.paragraphs[0]
    r   = p.add_run(); r.text = code
    r.font.size = Pt(10); r.font.name = "Courier New"
    r.font.color.rgb = RGBColor(0xc8, 0xd4, 0xe0)
    add_text(sl, expl, x+0.18, y+1.2, 2.7, 1.45, size=11, color=TEXT_LIGHT)

# ─────────────────────────────────────────────
# SLIDE 13 — Conclusion
# ─────────────────────────────────────────────
sl = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(sl)
slide_header(sl, "Conclusion", "Bilan du projet HistoryHub")

add_rect(sl, 0.3, 1.4, 8.0, 5.6, BG_CARD)
add_rect(sl, 0.3, 1.4, 0.08, 5.6, GOLD)

txb = sl.shapes.add_textbox(Inches(0.6), Inches(1.5), Inches(7.5), Inches(5.4))
tf  = txb.text_frame; tf.word_wrap = True

add_paragraph(tf, "Ce que ce projet m'a apporté", size=17, bold=True, color=GOLD)
add_paragraph(tf, "", size=7)
add_paragraph(tf, "Maîtrise complète de la structure HTML5 sémantique", size=13, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "Utilisation des balises sémantiques : header, nav, main, section, article, aside, footer", size=12, color=MUTED, bullet=True)
add_paragraph(tf, "", size=5)
add_paragraph(tf, "Intégration de tous les types de médias natifs", size=13, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "audio, video avec source et fallback, iframe, img avec alt", size=12, color=MUTED, bullet=True)
add_paragraph(tf, "", size=5)
add_paragraph(tf, "Création de formulaires complets et accessibles", size=13, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "7 types d'inputs, validation HTML5, liaison label/input", size=12, color=MUTED, bullet=True)
add_paragraph(tf, "", size=5)
add_paragraph(tf, "Conception d'un CSS organisé avec sélecteurs avancés", size=13, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "Variables :root, pseudo-classes, sélecteurs combinés, attributs", size=12, color=MUTED, bullet=True)
add_paragraph(tf, "", size=5)
add_paragraph(tf, "Thème visuel cohérent sur 2 pages", size=13, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "Palette sombre et marron doré, style musée, 384 lignes au total", size=12, color=MUTED, bullet=True)

add_rect(sl, 8.6, 1.4, 4.4, 5.6, BG_CARD)
add_rect(sl, 8.6, 1.4, 0.08, 5.6, ACCENT)
txb2 = sl.shapes.add_textbox(Inches(8.9), Inches(1.5), Inches(3.9), Inches(5.4))
tf2  = txb2.text_frame; tf2.word_wrap = True
add_paragraph(tf2, "Chiffres clés", size=17, bold=True, color=GOLD)
add_paragraph(tf2, "", size=8)
add_paragraph(tf2, "2 pages HTML", size=22, bold=True, color=WHITE)
add_paragraph(tf2, "index.html + archives.html", size=11, color=MUTED, italic=True)
add_paragraph(tf2, "", size=8)
add_paragraph(tf2, "384 lignes", size=22, bold=True, color=WHITE)
add_paragraph(tf2, "code total (sous la limite de 500)", size=11, color=MUTED, italic=True)
add_paragraph(tf2, "", size=8)
add_paragraph(tf2, "8 notions", size=22, bold=True, color=WHITE)
add_paragraph(tf2, "du cahier des charges couvertes", size=11, color=MUTED, italic=True)
add_paragraph(tf2, "", size=8)
add_paragraph(tf2, "1 fichier CSS", size=22, bold=True, color=WHITE)
add_paragraph(tf2, "commun aux deux pages", size=11, color=MUTED, italic=True)

# ─────────────────────────────────────────────
# SLIDE 14 — Annexe
# ─────────────────────────────────────────────
sl = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(sl)
slide_header(sl, "Annexe", "Références et ressources utilisées")

add_rect(sl, 0.3, 1.4, 5.9, 5.5, BG_CARD)
add_rect(sl, 0.3, 1.4, 0.08, 5.5, GOLD)
txb = sl.shapes.add_textbox(Inches(0.6), Inches(1.5), Inches(5.4), Inches(5.3))
tf  = txb.text_frame; tf.word_wrap = True
add_paragraph(tf, "Ressources techniques", size=15, bold=True, color=GOLD)
add_paragraph(tf, "", size=6)
add_paragraph(tf, "MDN Web Docs — developer.mozilla.org", size=12, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "Référence officielle HTML5 et CSS3", size=11, color=MUTED, italic=True)
add_paragraph(tf, "W3C Standards — w3.org", size=12, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "Standards officiels du Web", size=11, color=MUTED, italic=True)
add_paragraph(tf, "Picsum Photos — picsum.photos", size=12, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "Images placeholder pour les figures", size=11, color=MUTED, italic=True)
add_paragraph(tf, "Google Maps Embed API", size=12, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "Intégration des iframes de localisation", size=11, color=MUTED, italic=True)
add_paragraph(tf, "", size=8)
add_paragraph(tf, "Sources historiques", size=15, bold=True, color=GOLD)
add_paragraph(tf, "", size=6)
add_paragraph(tf, "UNESCO — Archives en ligne", size=12, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "Gallica — BnF", size=12, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "Archives Nationales — culture.gouv.fr", size=12, color=TEXT_LIGHT, bullet=True)
add_paragraph(tf, "Europeana — europeana.eu", size=12, color=TEXT_LIGHT, bullet=True)

add_rect(sl, 6.6, 1.4, 6.4, 5.5, BG_CARD)
add_rect(sl, 6.6, 1.4, 0.08, 5.5, ACCENT)
txb2 = sl.shapes.add_textbox(Inches(6.9), Inches(1.5), Inches(5.9), Inches(5.3))
tf2  = txb2.text_frame; tf2.word_wrap = True
add_paragraph(tf2, "Structure des fichiers", size=15, bold=True, color=GOLD)
add_paragraph(tf2, "", size=6)

fichiers = [
    ("index.html",    "151 lignes", "Page 1 — Hall d'Entrée"),
    ("archives.html", "160 lignes", "Page 2 — Archives"),
    ("style.css",     "73 lignes",  "Feuille de style commune"),
]
for nom, lg, desc in fichiers:
    add_paragraph(tf2, nom, size=13, bold=True, color=WHITE)
    add_paragraph(tf2, f"{lg}  —  {desc}", size=11, color=MUTED, italic=True)
    add_paragraph(tf2, "", size=5)

add_paragraph(tf2, "", size=6)
add_paragraph(tf2, "Balises HTML utilisées", size=15, bold=True, color=GOLD)
add_paragraph(tf2, "", size=6)
balises = [
    "Structurelles : header, nav, main, section, article, aside, footer",
    "Texte : h1→h6, p, strong, em, b, i, mark, small, br, hr",
    "Liens : a (href, mailto, tel, target, rel)",
    "Médias : img, figure, figcaption, audio, video, source, iframe",
    "Listes : ol, ul, li",
    "Tableaux : table, thead, tbody, tfoot, tr, th, td",
    "Formulaires : form, label, input, select, option, textarea, button",
]
for b in balises:
    add_paragraph(tf2, b, size=10, color=TEXT_LIGHT, bullet=True)

# ─────────────────────────────────────────────
# SLIDE 15 — Merci
# ─────────────────────────────────────────────
sl = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(sl)
add_rect(sl, 0, 0, 13.33, 7.5, BG_DARK)
add_rect(sl, 0, 3.0, 13.33, 1.6, BG_CARD)
add_rect(sl, 0, 2.98, 13.33, 0.06, GOLD)
add_rect(sl, 0, 4.56, 13.33, 0.06, GOLD)

add_text(sl, "Merci de votre attention", 0, 3.1, 13.33, 0.9,
         size=36, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(sl, "Questions ?", 0, 4.0, 13.33, 0.5,
         size=20, color=GOLD, align=PP_ALIGN.CENTER, italic=True)
add_text(sl, "HistoryHub — Musée Virtuel d'Histoire Contemporaine",
         0, 5.2, 13.33, 0.5, size=14, color=MUTED, align=PP_ALIGN.CENTER)
add_text(sl, "contact@historyhub.fr",
         0, 5.8, 13.33, 0.5, size=13, color=GOLD, align=PP_ALIGN.CENTER)

prs.save("/home/user/History/HistoryHub_Soutenance.pptx")
print("✓ Fichier créé : HistoryHub_Soutenance.pptx")
