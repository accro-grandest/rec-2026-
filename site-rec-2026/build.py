#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script de build du site REC! 2026 (Rencontres Europeennes de l'Economie Creative).

Lit les fiches web Excel (.xlsx) du dossier data/, les fusionne, trie les
evenements par jour puis par horaire, et genere un site statique multi-pages
a chemins relatifs : index.html, programme/<slug>.html et assets/style.css.

La donnee reste pilotee par les fichiers : modifier un .xlsx dans data/ puis
relancer "python3 build.py" regenere l'integralite du site.

Aucun tiret cadratin ni demi-cadratin n'est utilise nulle part (contrainte de
charte editoriale). Une verification finale le controle.
"""

import os
import re
import sys
import csv
import glob
import html
import base64
import unicodedata

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

ROOT = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(ROOT, "data")
PROG_DIR = os.path.join(ROOT, "programme")
ASSETS_DIR = os.path.join(ROOT, "assets")

# URL publique de base, utilisee pour les balises canonical et Open Graph.
# Laisser vide tant que le domaine final n'est pas connu : les balises d'URL
# absolue sont alors omises (le site reste 100 % fonctionnel en local).
BASE_URL = ""

# Colonnes attendues dans chaque fiche web (ordre exact des classeurs source).
COLUMNS = [
    "N°", "Jour", "Catégorie", "Parcours thématique", "Titre optimisé",
    "Accroche courte", "Description complète", "Ce que vous allez découvrir",
    "Pour qui ?", "Date", "Horaire", "Lieu", "Tarif / Accès", "Inscription",
    "Intervenant(s)", "Concept visuel", "Éléments graphiques", "Ambiance",
    "Prompt image (EN)", "Meta title", "Meta description", "Mots-clés SEO",
    "URL (slug)",
]

EVENT_TITLE = "REC! 2026"
EVENT_BASELINE = "Rencontres Européennes de l'Économie Créative"
EVENT_DATES = "8 au 14 juin 2026"
EVENT_CITY = "Strasbourg"

# Presentation officielle de REC!, a respecter partout. Editer ici met a jour
# le hero, la section presentation, les balises meta et le pied de page.
EVENT_TAGLINE = ("Une semaine pour faire dialoguer les industries culturelles "
                 "et créatives du Rhin supérieur et d'Europe.")

PRES_HEADING = "Une semaine pour l'économie créative européenne"

PRES_PARAS = [
    "REC! réunit professionnels, étudiants et grand public autour des "
    "industries culturelles et créatives. Du studio à la scène, de l'atelier "
    "au plateau, la manifestation met en lumière les talents du Grand Est et "
    "tisse des liens avec les écosystèmes créatifs européens.",

    "Organisée par ACCRO, cluster des industries culturelles et "
    "créatives du Grand Est, REC! 2026 se déploie sur sept jours à Strasbourg. "
    "Les premiers jours sont consacrés aux masterclass, ateliers et rencontres "
    "professionnelles ; le milieu de semaine accueille une délégation "
    "européenne ; le week-end ouvre grand les portes au public avec un village "
    "créatif, des performances et des animations au cœur de la Manufacture des "
    "Tabacs.",
]

# Resume court (balise meta description de l'accueil), derive de la tagline.
EVENT_META_DESC = ("REC! 2026, Rencontres Européennes de l'Économie Créative. "
                   "Une semaine (8 au 14 juin) pour faire dialoguer les "
                   "industries culturelles et créatives du Rhin supérieur et "
                   "d'Europe, à Strasbourg. Organisée par ACCRO.")

# Accroche signature, reprise de l'affiche (direction artistique Marion Barats).
EVENT_PUNCHLINE = "Quand l'Europe créative entre en scène."
EVENT_VENUE = "Manufacture des Tabacs"

# Lieux de REC! affiches dans la frise du hero (liste editoriale fixe).
HERO_LIEUX = [
    "Manufacture des Tabacs",
    "Campus NEXTMED",
    "Quartier Gare",
    "la Laiterie",
    "Garage Coop",
    "Ateliers éclairés",
    "Kaleidoscoop",
    "Quartier européen",
    "Espaces publics",
]

# Les 3 temps forts de REC! 2026 : progression geographique transfrontalier ->
# europeen -> grand public. Sert a la fois au hero (mise en avant) et a la
# navigation du programme (onglets). days = numeros de jour rattaches au temps
# (partition stricte pour le filtrage), dates = libelle affiche dans le hero.
TEMPS_FORTS = [
    {
        "key": "transfrontalier",
        "num": "01",
        "name": "Transfrontalier",
        "dates": "8 → 10 juin",
        "days": (8, 9, 10),
        "public": "Professionnels et écosystèmes ICC du Rhin supérieur",
        "desc": ("Forum transfrontalier pour les écosystèmes ICC du Rhin "
                 "supérieur, workshops, hackathon inter-écoles, rencontres "
                 "bilatérales"),
    },
    {
        "key": "europeen",
        "num": "02",
        "name": "Européen",
        "dates": "10 → 12 juin",
        "days": (11, 12),
        "public": "Délégation européenne et acteurs ICC",
        "desc": ("Présence d'une dizaine d'organisations issues de plusieurs "
                 "pays européens, interconnaissance, prospective et "
                 "coopérations"),
    },
    {
        "key": "grand-public",
        "num": "03",
        "name": "Grand public",
        "dates": "13 → 14 juin",
        "days": (13, 14),
        "public": "Ouvert à tous",
        "desc": ("Exposition, marché de créateurs, fablab, concerts, ateliers, "
                 "talks, plateau radio, guinguettes"),
    },
]


def temps_for(ev):
    """Rattache un evenement a un temps fort selon son numero de jour."""
    d = day_number(ev["Jour"])
    if d in (11, 12):
        return "europeen"
    if d >= 13:
        return "grand-public"
    return "transfrontalier"


def temps_meta(key):
    for t in TEMPS_FORTS:
        if t["key"] == key:
            return t
    return TEMPS_FORTS[0]

# Grain (bruit) facon affiche : SVG feTurbulence encode en data URI base64,
# applique en surimpression sur les aplats et les blobs.
_GRAIN_SVG = (
    "<svg xmlns='http://www.w3.org/2000/svg' width='200' height='200'>"
    "<filter id='n'><feTurbulence type='fractalNoise' baseFrequency='0.82' "
    "numOctaves='2' stitchTiles='stitch'/>"
    "<feColorMatrix type='saturate' values='0'/></filter>"
    "<rect width='100%' height='100%' filter='url(#n)'/></svg>"
)
GRAIN_URI = "data:image/svg+xml;base64," + base64.b64encode(
    _GRAIN_SVG.encode("utf-8")).decode("ascii")


# ---------------------------------------------------------------------------
# Nettoyage : suppression stricte des tirets cadratin et demi-cadratin
# ---------------------------------------------------------------------------

# Caracteres a bannir : cadratin, demi-cadratin, barre horizontale, tiret de
# figure, moins typographique. Remplaces par une ponctuation neutre.
_DASH_CHARS = "—–―‒−"


def no_emdash(text):
    """Remplace tout tiret cadratin / demi-cadratin par une ponctuation simple.

    " mot - mot " entoure d'espaces devient ", "; colle a un mot il devient
    deux-points ou disparait selon le contexte. On normalise ensuite les
    espaces et virgules en double.
    """
    if text is None:
        return ""
    s = str(text)
    # Cas " X - Y " (tiret entoure d'espaces) : separateur de proposition.
    s = re.sub(r"\s*[" + _DASH_CHARS + r"]\s+", ", ", s)
    # Cas restants (tiret colle) : on remplace par un deux-points lisible.
    s = re.sub(r"[" + _DASH_CHARS + r"]", " : ", s)
    # Normalisation : pas de virgule precedee d'espace, pas de double virgule.
    s = re.sub(r"\s+,", ",", s)
    s = re.sub(r",\s*,", ",", s)
    s = re.sub(r"[ \t]{2,}", " ", s)
    return s.strip()


# Mots francais a vraie ligature oe (liste blanche, pour ne pas toucher
# "coexister", "coefficient", "moelle", "goeland", etc. qui gardent "oe").
# Le \w* final couvre les pluriels et derives (oeuvres, voeux, manoeuvrer...).
_OE_STEMS = (
    r"coeurs?|soeurs?|oeuvr\w*|manoeuvr\w*|oeil|oeils?|boeufs?|oeufs?|"
    r"voeux?|noeuds?|moeurs|oenolog\w*|oesophag\w*|foetus|coeliaqu\w*|"
    r"oedem\w*|oecumen\w*"
)
_OE_RE = re.compile(r"(?i)\b(" + _OE_STEMS + r")")


def _oe_ligature(text):
    """Remplace 'oe' par la ligature 'oe' dans les seuls mots de la liste blanche.

    La casse est preservee : Coeur devient Coeur, COEUR devient COEUR, coeur
    devient coeur (ligature 'oe' rendue par le caractere unique oe / OE).
    """
    def fix_word(m):
        word = m.group(0)
        return re.sub(
            r"[oO][eE]",
            lambda mm: "Œ" if mm.group(0)[0].isupper() else "œ",
            word, count=1)
    return _OE_RE.sub(fix_word, text)


def clean(value):
    """Nettoie une valeur de cellule : chaine, sans tiret cadratin, ligatures ok."""
    if value is None:
        return ""
    return _oe_ligature(no_emdash(str(value))).strip()


def esc(value):
    """Echappe pour insertion sure dans le HTML (texte)."""
    return html.escape(clean(value), quote=True)


def esc_attr(value):
    """Echappe pour insertion dans un attribut HTML."""
    return html.escape(clean(value), quote=True)


# ---------------------------------------------------------------------------
# Lecture des classeurs Excel
# ---------------------------------------------------------------------------

def load_rows():
    """Charge et fusionne toutes les fiches web du dossier data/."""
    try:
        import openpyxl
    except ImportError:
        sys.exit("ERREUR : le module openpyxl est requis. Installez-le avec :\n"
                 "  python3 -m pip install openpyxl")

    files = sorted(glob.glob(os.path.join(DATA_DIR, "*.xlsx")))
    files = [f for f in files if not os.path.basename(f).startswith("~$")]
    if not files:
        sys.exit("ERREUR : aucun fichier .xlsx trouve dans " + DATA_DIR)

    rows = []
    for path in files:
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb.active
        for r in range(2, ws.max_row + 1):
            cells = [c.value for c in ws[r]]
            # Ligne vide (ni numero ni titre) : on saute.
            if (cells[0] in (None, "")) and (len(cells) < 5 or cells[4] in (None, "")):
                continue
            record = {}
            for i, col in enumerate(COLUMNS):
                record[col] = clean(cells[i]) if i < len(cells) else ""
            record["_source"] = os.path.basename(path)
            rows.append(record)
    return rows


# ---------------------------------------------------------------------------
# Tri chronologique
# ---------------------------------------------------------------------------

def day_number(jour):
    """Extrait le premier numero de jour d'un libelle (ex. 'Lundi 8 juin' -> 8)."""
    m = re.search(r"\b(\d{1,2})\b", jour or "")
    return int(m.group(1)) if m else 99


def start_minutes(horaire):
    """Extrait l'heure de debut en minutes. Sans horaire chiffre : tres grand."""
    m = re.search(r"(\d{1,2})\s*h\s*(\d{2})?", horaire or "")
    if not m:
        return 10000
    h = int(m.group(1))
    mi = int(m.group(2)) if m.group(2) else 0
    return h * 60 + mi


def sort_key(ev):
    try:
        num = int(re.sub(r"\D", "", str(ev.get("N°", ""))) or 99)
    except ValueError:
        num = 99
    return (day_number(ev["Jour"]), start_minutes(ev["Horaire"]), num)


# ---------------------------------------------------------------------------
# Slugs et chemins
# ---------------------------------------------------------------------------

def slugify(text):
    """Genere un slug ASCII a partir d'un texte (fallback si la cellule est vide)."""
    t = (text or "").replace("œ", "oe").replace("Œ", "OE")
    t = t.replace("æ", "ae").replace("Æ", "AE")
    t = unicodedata.normalize("NFKD", t)
    t = t.encode("ascii", "ignore").decode("ascii").lower()
    t = re.sub(r"[^a-z0-9]+", "-", t).strip("-")
    return t or "evenement"


def event_slug(ev):
    """Slug nu de l'evenement (sans extension), base des noms de fichiers."""
    raw = ev.get("URL (slug)", "")
    last = raw.rstrip("/").split("/")[-1] if raw else ""
    last = last.lower().replace("œ", "oe").replace("æ", "ae")
    last = re.sub(r"[^a-z0-9\-]", "", last)
    if not last:
        last = slugify(ev.get("Titre optimisé", ""))
    return last


def page_name(ev):
    """Nom de fichier de la page evenement, derive du slug fourni dans l'Excel."""
    return event_slug(ev) + ".html"


# ---------------------------------------------------------------------------
# Visuels portrait (format Instagram 1080 x 1350, ratio 4:5) par evenement
# ---------------------------------------------------------------------------

# Dossier des visuels. Deposez-y le vrai visuel portrait d'un evenement sous le
# nom <slug>.jpg (ou .png / .webp) : le build l'utilise automatiquement a la
# place du placeholder SVG genere ici. Les fichiers raster ne sont jamais
# supprimes par le build.
EVENTS_IMG_SUBDIR = "events"
RASTER_EXT = (".jpg", ".jpeg", ".png", ".webp")
IMG_W = 1080   # largeur du visuel, en pixels
IMG_H = 1350   # hauteur du visuel, en pixels (portrait 4:5, standard Instagram)


def _events_dir():
    return os.path.join(ASSETS_DIR, EVENTS_IMG_SUBDIR)


def find_raster(slug):
    """Retourne le nom du visuel raster fourni pour ce slug, sinon None."""
    for ext in RASTER_EXT:
        if os.path.exists(os.path.join(_events_dir(), slug + ext)):
            return slug + ext
    return None


def event_image_file(ev):
    """Nom de fichier du visuel a utiliser : raster fourni sinon placeholder SVG."""
    slug = event_slug(ev)
    return find_raster(slug) or (slug + ".svg")


def event_image_src(ev, prefix):
    """Chemin relatif du visuel portrait de l'evenement, depuis la page courante."""
    return prefix + "assets/" + EVENTS_IMG_SUBDIR + "/" + event_image_file(ev)


def _svg_esc(text):
    """Echappe le texte insere dans un SVG."""
    return (clean(text).replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


def _wrap_chars(text, width, max_lines):
    """Decoupe un texte en lignes d'au plus `width` caracteres (police monospace)."""
    words = text.split()
    lines, cur = [], ""
    for w in words:
        while len(w) > width:  # mot plus long que la ligne : coupe dure
            if cur:
                lines.append(cur)
                cur = ""
            lines.append(w[:width])
            w = w[width:]
        if not cur:
            cur = w
        elif len(cur) + 1 + len(w) <= width:
            cur += " " + w
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    if len(lines) > max_lines:
        lines = lines[:max_lines]
        last = lines[-1]
        lines[-1] = (last[:width - 1].rstrip() + "...") if len(last) > width - 3 else last + "..."
    return lines


def build_event_svg(ev):
    """Genere un placeholder portrait 1080x1350 (4:5) a la charte REC!.

    Bichromie stricte : fond Bleu Glowing, formes et accents Orange, texte blanc.
    Trame de points et blobs flous repris du decor du site.
    """
    title = (ev["Titre optimisé"] or EVENT_TITLE).upper()
    cat = (ev["Catégorie"] or "").upper()
    day = ev["Jour"] or ""
    horaire = ev["Horaire"] or ""

    lines = _wrap_chars(title, 17, 5)
    line_h = 100
    first_y = 520
    title_spans = "".join(
        '<tspan x="80" dy="{}">{}</tspan>'.format(0 if i == 0 else line_h, _svg_esc(ln))
        for i, ln in enumerate(lines))

    # Etiquette de format : rectangle orange dimensionne au texte (monospace).
    cat_w = max(0, len(cat)) * 22 + 56
    cat_block = ""
    if cat:
        cat_block = (
            '<rect x="80" y="320" width="{w}" height="64" fill="#FF5C00"/>'
            '<text x="{tx}" y="363" font-family="\'Space Mono\',\'Courier New\',monospace" '
            'font-size="30" font-weight="700" fill="#ffffff" '
            'letter-spacing="2">{t}</text>'
        ).format(w=cat_w, tx=80 + 28, t=_svg_esc(cat))

    meta_line = _svg_esc(", ".join(p for p in [day, horaire] if p))

    return (
        '<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" '
        'viewBox="0 0 {w} {h}" role="img">'
        '<defs>'
        '<pattern id="d" width="40" height="40" patternUnits="userSpaceOnUse">'
        '<circle cx="4" cy="4" r="3.2" fill="#ffffff" opacity="0.14"/></pattern>'
        '<filter id="b" x="-60%" y="-60%" width="220%" height="220%">'
        '<feGaussianBlur stdDeviation="70"/></filter>'
        '</defs>'
        '<rect width="{w}" height="{h}" fill="#3F12FC"/>'
        '<circle cx="980" cy="130" r="340" fill="#FF5C00" opacity="0.65" filter="url(#b)"/>'
        '<circle cx="120" cy="1290" r="300" fill="#FF5C00" opacity="0.45" filter="url(#b)"/>'
        '<rect width="{w}" height="{h}" fill="url(#d)"/>'
        # Logo REC! (sans geometrique facon Gotham), point d'exclamation en orange.
        '<text x="80" y="152" font-family="Montserrat,\'Arial Black\',Arial,sans-serif" '
        'font-size="76" font-weight="800" fill="#ffffff" letter-spacing="1">'
        'REC<tspan fill="#FF5C00">!</tspan></text>'
        '<text x="80" y="192" font-family="Montserrat,Arial,sans-serif" '
        'font-size="19" font-weight="500" fill="#ffffff" opacity="0.85" letter-spacing="1">'
        'RENCONTRES EUROPEENNES DE L\'ECONOMIE CREATIVE</text>'
        + cat_block +
        '<text y="{fy}" font-family="\'Space Mono\',\'Courier New\',monospace" '
        'font-size="76" font-weight="700" fill="#ffffff" letter-spacing="1">{spans}</text>'
        '<rect x="80" y="1200" width="160" height="6" fill="#FF5C00"/>'
        '<text x="80" y="1268" font-family="\'Space Mono\',\'Courier New\',monospace" '
        'font-size="32" font-weight="700" fill="#ffffff" letter-spacing="1">{meta}</text>'
        '</svg>'
    ).format(w=IMG_W, h=IMG_H, fy=first_y, spans=title_spans, meta=meta_line)


# ---------------------------------------------------------------------------
# Fragments graphiques partages (decor de charte)
# ---------------------------------------------------------------------------

def decor():
    """Blobs organiques flous + trame de points, en arriere-plan d'une section."""
    return (
        '<div class="decor" aria-hidden="true">'
        '<span class="blob blob-a"></span>'
        '<span class="blob blob-b"></span>'
        '<span class="dots"></span>'
        '</div>'
    )


def hero_bg():
    """Fond duotone granuleux facon affiche : gros blobs organiques + grain.

    Reproduit le melange bleu / orange flou de l'affiche (direction artistique
    Marion Barats). Les blobs derivent lentement, le grain donne la texture.
    """
    blobs = "".join('<span class="aurora-blob a{}"></span>'.format(i)
                    for i in range(1, 6))
    return (
        '<div class="aurora" aria-hidden="true">'
        + blobs
        + '<span class="aurora-grain"></span>'
        '</div>'
    )


def aurora_section():
    """Variante douce du fond aurora pour les sections et le footer.

    Meme style granuleux que le hero (degrade duotone + grain), mais les halos
    orange sont en peripherie et attenues, et tout est statique : le texte blanc
    reste parfaitement lisible et la performance est preservee.
    """
    return (
        '<div class="aurora aurora-soft" aria-hidden="true">'
        '<span class="aurora-blob a1"></span>'
        '<span class="aurora-blob a3"></span>'
        '<span class="aurora-blob a4"></span>'
        '<span class="aurora-grain"></span>'
        '</div>'
    )


def logo(href, prefix):
    """Logo ACCRO (organisateur) en blanc, dans l'en-tete."""
    return (
        '<a class="logo" href="' + href + '" aria-label="ACCRO, accueil REC! 2026">'
        '<img class="logo-accro" src="' + prefix + 'assets/accro-blanc.png" '
        'alt="ACCRO" width="737" height="249">'
        '</a>'
    )


def lang_switch():
    """Selecteur de langue FR / EN / DE (traduction automatique de tout le site)."""
    return (
        '<div class="lang-switch notranslate" translate="no" role="group" '
        'aria-label="Choisir la langue, choose language, Sprache wahlen">'
        '<button type="button" class="lang-btn is-active" data-lang="fr" '
        'aria-pressed="true" lang="fr">FR</button>'
        '<button type="button" class="lang-btn" data-lang="en" '
        'aria-pressed="false" lang="en">EN</button>'
        '<button type="button" class="lang-btn" data-lang="de" '
        'aria-pressed="false" lang="de">DE</button>'
        '</div>'
    )


def header(prefix):
    """En-tete sticky avec navigation et menu mobile. prefix gere les chemins."""
    sum_ic = ('<svg class="summary-ic" viewBox="0 0 24 24" width="18" height="18" '
              'fill="none" stroke="currentColor" stroke-width="2" '
              'stroke-linecap="round" aria-hidden="true">'
              '<path d="M4 6h16"/><path d="M4 12h16"/><path d="M4 18h10"/></svg>')
    return (
        '<a class="skip-link" href="#contenu">Aller au contenu</a>'
        '<header class="site-header">'
        '<div class="wrap header-inner">'
        '<button class="summary-toggle" id="summary-toggle" aria-haspopup="dialog" '
        'aria-expanded="false" aria-controls="summary-panel" '
        'aria-label="Sommaire de la navigation">' + sum_ic + '</button>'
        + logo(prefix + "index.html", prefix)
        + '<div class="header-end">'
        '<nav id="nav-menu" class="nav" aria-label="Navigation principale">'
        '<a href="' + prefix + 'index.html#presentation">À propos</a>'
        '<a href="' + prefix + 'index.html#programme">Programme</a>'
        '<a href="' + prefix + 'index.html#infos">Infos pratiques</a>'
        '<a class="nav-cta" href="' + prefix + 'index.html#programme">Voir le programme</a>'
        '</nav>'
        + lang_switch()
        + '<button class="nav-toggle" aria-expanded="false" aria-controls="nav-menu" '
          'aria-label="Ouvrir le menu">'
          '<span></span><span></span><span></span></button>'
        '</div>'
        '</div>'
        '</header>'
        + summary_panel(prefix)
    )


def summary_panel(prefix):
    """Panneau lateral recapitulant toute la navigation du site (sommaire)."""
    p = prefix + "index.html"
    return (
        '<div class="summary-panel" id="summary-panel" hidden>'
        '<div class="summary-scrim" data-summary-close></div>'
        '<aside class="summary-inner" role="dialog" aria-modal="true" '
        'aria-label="Sommaire de la navigation">'
        '<div class="summary-head">'
        '<p class="summary-title">Sommaire</p>'
        '<button class="summary-close" data-summary-close aria-label="Fermer le sommaire">'
        'Fermer</button>'
        '</div>'
        '<nav class="summary-nav" aria-label="Plan du site">'
        '<a class="summary-link" href="' + p + '#presentation">À propos</a>'
        '<a class="summary-link" href="' + p + '#programme">Programme</a>'
        '<div class="summary-subs">'
        + "".join(
            '<a class="summary-sub" href="' + p + '#programme" data-temps="'
            + t["key"] + '">' + esc(t["name"]) + ' &middot; ' + esc(t["dates"]) + '</a>'
            for t in TEMPS_FORTS)
        + '</div>'
        '<a class="summary-link" href="' + p + '#infos">Infos pratiques</a>'
        '</nav>'
        '<div class="summary-foot">'
        '<a class="btn btn-accent" href="' + p + '#programme" data-summary-close>'
        'Voir le programme</a>'
        '</div>'
        '</aside>'
        '</div>'
    )


def footer(prefix):
    """Pied de page : credits, direction artistique, mentions institutionnelles."""
    return (
        '<footer class="site-footer">'
        + aurora_section()
        + '<div class="wrap footer-grid">'
        '<div class="footer-brand">'
        '<img class="footer-accro" src="' + prefix + 'assets/accro-blanc.png" '
        'alt="ACCRO" width="737" height="249">'
        '<p class="footer-base">accompagne et dynamise les industries '
        'culturelles et créatives de Strasbourg et sa région.</p>'
        '<a class="footer-link" href="https://accro-grandest.fr" '
        'target="_blank" rel="noopener">accro-grandest.fr</a>'
        '</div>'
        '<div class="footer-col">'
        '<p class="footer-title">Organisation</p>'
        '<p>Organisée par ACCRO, cluster des industries culturelles '
        'et créatives du Grand Est. Une démarche de pair à pair, d\'écosystème à '
        'écosystème, à l\'échelle transfrontalière du Rhin supérieur.</p>'
        '<p>Avec le soutien de l\'Eurométropole de Strasbourg.</p>'
        '</div>'
        '<div class="footer-col">'
        '<p class="footer-title">Navigation</p>'
        '<p class="footer-nav">'
        '<a href="' + prefix + 'index.html#presentation">À propos</a>'
        '<a href="' + prefix + 'index.html#programme">Programme</a>'
        '<a href="' + prefix + 'index.html#infos">Infos pratiques</a>'
        '</p>'
        '</div>'
        '</div>'
        # Bandeau officiel des partenaires institutionnels, sur panneau blanc
        # (logos en couleurs reglementaires : exception bichromie assumee).
        '<div class="wrap">'
        '<div class="footer-partners">'
        '<img src="' + prefix + 'assets/partenaires-blanc.png" loading="lazy" '
        'width="1600" height="458" '
        'alt="Projet soutenu par le Contrat triennal Strasbourg capitale '
        'européenne 2024-2026, avec le soutien de la Préfecture de la Région '
        'Grand Est, de la Région Grand Est, de la Collectivité européenne '
        'd\'Alsace et de l\'Eurométropole de Strasbourg.">'
        '</div>'
        '</div>'
        '<div class="wrap footer-bottom">'
        '<p>REC! 2026, ' + EVENT_CITY + '. Tous droits réservés.</p>'
        '</div>'
        '</footer>'
    )


# ---------------------------------------------------------------------------
# Page : index.html
# ---------------------------------------------------------------------------

def cselect(cid, label, default_label, values):
    """Menu deroulant personnalise (charte REC!), remplace un <select> natif.

    La liste deroulante et sa barre de defilement sont entierement stylees
    (le popup natif d'un <select> ne l'est pas).
    """
    opts = ['<li class="cselect-opt is-active" role="option" data-value="" '
            'aria-selected="true">' + esc(default_label) + '</li>']
    opts += ['<li class="cselect-opt" role="option" data-value="' + esc_attr(v)
             + '" aria-selected="false">' + esc(v) + '</li>' for v in values]
    return (
        '<div class="field">'
        '<label id="' + cid + '-lab">' + esc(label) + '</label>'
        '<div class="cselect" id="' + cid + '" data-value="">'
        '<button type="button" class="cselect-btn" aria-haspopup="listbox" '
        'aria-expanded="false" aria-labelledby="' + cid + '-lab ' + cid + '-val">'
        '<span class="cselect-value" id="' + cid + '-val">' + esc(default_label)
        + '</span><span class="cselect-caret" aria-hidden="true"></span></button>'
        '<ul class="cselect-list" role="listbox" hidden>' + "".join(opts) + '</ul>'
        '</div></div>'
    )


def render_index(events):
    jours = unique_in_order(ev["Jour"] for ev in events)
    cats = unique_in_order(ev["Catégorie"] for ev in events)
    parcours = unique_in_order(ev["Parcours thématique"] for ev in events)

    options_jour = "".join(
        '<option value="' + esc_attr(j) + '">' + esc(j) + '</option>' for j in jours)
    options_cat = "".join(
        '<option value="' + esc_attr(c) + '">' + esc(c) + '</option>' for c in cats)
    options_parc = "".join(
        '<option value="' + esc_attr(p) + '">' + esc(p) + '</option>' for p in parcours)

    # Libelle de jour le plus court par numero de jour (entete d'agenda propre).
    day_labels = {}
    for ev in events:
        d = day_number(ev["Jour"])
        lbl = ev["Jour"]
        if d not in day_labels or len(lbl) < len(day_labels[d]):
            day_labels[d] = lbl

    # Groupes par jour (les evenements sont deja tries par jour puis horaire).
    day_groups = []
    for ev in events:
        d = day_number(ev["Jour"])
        if not day_groups or day_groups[-1][0] != d:
            day_groups.append((d, [ev]))
        else:
            day_groups[-1][1].append(ev)

    # Agenda : une section par jour, chaque jour rattache a un temps fort.
    agenda_html = ""
    for d, evs in day_groups:
        tkey = temps_for(evs[0])
        tname = temps_meta(tkey)["name"]
        cards_html = "".join(render_card(ev) for ev in evs)
        agenda_html += (
            '<section class="day-group reveal" data-temps="' + tkey + '">'
            '<div class="day-head">'
            '<h3 class="day-head-name">' + esc(day_labels[d]) + '</h3>'
            '<span class="day-head-temps temps-' + tkey + '">' + esc(tname) + '</span>'
            '<span class="day-head-count">' + str(len(evs)) + '</span>'
            '</div>'
            '<div class="card-grid">' + cards_html + '</div>'
            '</section>'
        )

    # Onglets de navigation par temps fort (+ "Tout"). Comptes par temps.
    temps_counts = {t["key"]: sum(1 for ev in events if temps_for(ev) == t["key"])
                    for t in TEMPS_FORTS}
    tabs_html = (
        '<button type="button" class="temps-tab is-active" data-temps="" '
        'data-public="Tous les publics, des professionnels au grand public" '
        'data-dates="8 → 14 juin 2026" aria-pressed="true">'
        '<span class="tab-name">Tout le programme</span>'
        '<span class="tab-count">' + str(len(events)) + '</span></button>'
    )
    for t in TEMPS_FORTS:
        tabs_html += (
            '<button type="button" class="temps-tab temps-' + t["key"] + '" '
            'data-temps="' + t["key"] + '" '
            'data-public="' + esc_attr(t["public"]) + '" '
            'data-dates="' + esc_attr(t["dates"]) + ' 2026" aria-pressed="false">'
            '<span class="tab-name">' + esc(t["name"]) + '</span>'
            '<span class="tab-count">' + str(temps_counts[t["key"]]) + '</span></button>'
        )

    meta_desc = EVENT_META_DESC

    head = build_head(
        title="REC! 2026 | Rencontres Européennes de l'Économie Créative, Strasbourg",
        description=meta_desc,
        keywords=("REC 2026, économie créative, industries culturelles et "
                  "créatives, Strasbourg, ACCRO, Grand Est, Rhin supérieur, "
                  "Creative Europe, programme"),
        prefix="",
        og_type="website",
        page_url=BASE_URL.rstrip("/") + "/index.html" if BASE_URL else "",
    )

    # Les 3 temps forts en timeline (progression transfrontalier -> europeen ->
    # grand public). Chaque etape mene au programme filtre sur ce temps.
    temps_html = "".join(
        '<a class="temps-step reveal" href="#programme" data-temps="' + t["key"] + '">'
        '<span class="temps-num">' + esc(t["num"]) + '</span>'
        '<span class="temps-name">' + esc(t["name"]) + '</span>'
        '<span class="temps-dates">' + esc(t["dates"]) + '</span>'
        '<span class="temps-desc">' + esc(t["desc"]) + '</span>'
        '<span class="temps-go">Voir les rendez-vous</span>'
        '</a>'
        for t in TEMPS_FORTS)

    # Deux frises du hero, memes marges, sens de defilement opposes.
    # Frise des parcours thematiques (pastilles cliquables, filtre le programme).
    parcours_chips = "".join(
        '<button type="button" class="m-chip m-chip-btn" data-parcours="'
        + esc_attr(p) + '">' + esc(p) + '</button>' for p in parcours)
    parcours_frise = (
        '<div class="frise hero-frise reveal" aria-label="Parcours thématiques, '
        'cliquez pour filtrer le programme">'
        '<div class="marquee-track">' + parcours_chips + parcours_chips + '</div>'
        '</div>')
    # Frise des lieux (liste editoriale fixe), defile en sens inverse.
    lieux_chips = "".join('<span class="m-chip">' + esc(l) + '</span>' for l in HERO_LIEUX)
    venues_frise = (
        '<div class="frise hero-frise hero-frise-rev reveal" aria-label="Les lieux de REC! 2026">'
        '<div class="marquee-track">' + lieux_chips + lieux_chips + '</div>'
        '</div>')

    hero = (
        '<section class="hero" id="haut">'
        + hero_bg()
        + '<div class="wrap hero-inner">'
        '<h1 class="hero-logo-wrap reveal">'
        '<img class="hero-logo" src="assets/logo-rec-blanc.png" '
        'alt="REC! 2026, Rencontres Européennes de l\'Économie Créative" '
        'width="2362" height="1361"></h1>'
        '<p class="hero-punch reveal">' + esc(EVENT_PUNCHLINE) + '</p>'
        '<div class="hero-temps">' + temps_html + '</div>'
        '<p class="hero-frise-label reveal">Parcours thématique</p>'
        + parcours_frise
        + '<p class="hero-frise-label reveal">Les lieux de REC! 2026</p>'
        + venues_frise
        + '<div class="hero-actions reveal">'
        '<a class="btn btn-accent" href="#programme">Voir le programme</a>'
        '<a class="btn btn-ghost" href="#presentation">Découvrir REC!</a>'
        '</div>'
        '<a class="hero-scroll" href="#presentation" aria-label="Faire défiler vers le contenu">'
        '<span class="hero-scroll-dot"></span></a>'
        '</div>'
        '</section>'
    )

    pres_paras = "".join('<p class="reveal">' + esc(p) + "</p>" for p in PRES_PARAS)
    presentation = (
        '<section id="presentation" class="section section-light">'
        + aurora_section()
        + '<div class="wrap measure">'
        '<p class="eyebrow reveal">À propos</p>'
        '<h2 class="section-title reveal">' + esc(PRES_HEADING) + '</h2>'
        + pres_paras
        + '<p class="institutional reveal">Projet soutenu par le Contrat triennal '
        'Strasbourg Capitale européenne. Avec le soutien de l\'Eurométropole de '
        'Strasbourg.</p>'
        '</div>'
        '</section>'
    )

    programme = (
        '<section id="programme" class="section section-dark">'
        + aurora_section()
        + '<div class="wrap">'
        '<p class="eyebrow on-dark reveal">Programme</p>'
        '<h2 class="section-title on-dark reveal">' + str(len(events))
        + ' rendez-vous, 3 temps forts</h2>'
        '<p class="section-intro on-dark reveal">Choisissez un temps fort de la '
        'semaine, puis affinez par format ou par parcours. Le programme '
        's\'affiche jour par jour.</p>'
        # Onglets fixes par temps fort (navigation principale).
        '<div class="temps-tabs reveal" id="temps-tabs" role="tablist" '
        'aria-label="Temps forts">' + tabs_html + '</div>'
        # Descripteur du temps fort actif (dates + public).
        '<div class="temps-descriptor reveal" id="temps-desc" aria-live="polite">'
        '<span class="td-dates">8 → 14 juin 2026</span>'
        '<span class="td-public">Tous les publics, des professionnels au grand public</span>'
        '</div>'
        # Affinage secondaire (format et parcours), menus personnalises a la charte.
        '<form class="refine reveal" id="filters" aria-label="Affiner le programme">'
        + cselect("f-cat", "Format", "Tous les formats", cats)
        + cselect("f-parcours", "Parcours thématique", "Tous les parcours", parcours)
        + '<button type="button" id="f-reset" class="btn-reset">Tout réafficher</button>'
        '<p class="result-count" id="result-count" aria-live="polite"></p>'
        '</form>'
        '<div class="agenda" id="agenda">' + agenda_html + '</div>'
        '<p class="no-result" id="no-result" hidden>Aucun rendez-vous ne '
        'correspond à votre sélection. Changez de temps fort ou réaffichez tout.</p>'
        '</div>'
        '</section>'
    )

    infos = (
        '<section id="infos" class="section section-light">'
        + aurora_section()
        + '<div class="wrap">'
        '<p class="eyebrow reveal">Infos pratiques</p>'
        '<h2 class="section-title reveal">Préparer votre venue</h2>'
        '<div class="infos-grid">'
        '<div class="info-block reveal"><h3>Dates et lieu</h3><p>Du 8 au 14 juin '
        '2026, sept jours de programmation. ' + esc(EVENT_CITY) + '.</p></div>'
        '<div class="info-block reveal"><h3>Accès</h3><p>La plupart des rendez-vous '
        'sont gratuits. Certains formats demandent une inscription préalable '
        'ou se tiennent sur invitation.</p></div>'
        '<div class="info-block reveal"><h3>Public</h3><p>Professionnels des ICC, '
        'porteurs de projet, étudiants et grand public curieux.</p></div>'
        '<div class="info-block reveal"><h3>Organisation</h3><p>Organisée par ACCRO, '
        'cluster des industries culturelles et créatives du Grand '
        'Est, avec le soutien de l\'Eurométropole de Strasbourg.</p></div>'
        '</div>'
        '</div>'
        '</section>'
    )

    body = (header("") + '<main id="contenu">'
            + hero + presentation + programme + infos
            + '</main>' + footer("") + menu_script() + motion_script()
            + index_script() + translate_block())

    return ("<!DOCTYPE html>\n<html lang=\"fr\">\n<head>\n" + head
            + "\n</head>\n<body>\n" + body + "\n</body>\n</html>\n")


# Petites icones SVG (trait), conformes a la charte (pas d'emoji).
ICON_CLOCK = ('<svg class="ic" viewBox="0 0 24 24" width="15" height="15" '
              'fill="none" stroke="currentColor" stroke-width="2" '
              'stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">'
              '<circle cx="12" cy="12" r="9"/><path d="M12 7.5V12l3 2"/></svg>')
ICON_PIN = ('<svg class="ic" viewBox="0 0 24 24" width="15" height="15" '
            'fill="none" stroke="currentColor" stroke-width="2" '
            'stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">'
            '<path d="M12 21s7-6 7-11a7 7 0 1 0-14 0c0 5 7 11 7 11z"/>'
            '<circle cx="12" cy="10" r="2.5"/></svg>')


def render_card(ev):
    href = "programme/" + page_name(ev)
    img = event_image_src(ev, "")
    alt = "Visuel de l'événement : " + ev["Titre optimisé"]
    return (
        '<a class="card reveal" href="' + esc_attr(href) + '"'
        ' data-jour="' + esc_attr(ev["Jour"]) + '"'
        ' data-temps="' + temps_for(ev) + '"'
        ' data-cat="' + esc_attr(ev["Catégorie"]) + '"'
        ' data-parcours="' + esc_attr(ev["Parcours thématique"]) + '">'
        '<span class="card-media">'
        '<img src="' + esc_attr(img) + '" alt="' + esc_attr(alt) + '" '
        'width="' + str(IMG_W) + '" height="' + str(IMG_H) + '" loading="lazy">'
        '<span class="card-cat">' + esc(ev["Catégorie"]) + '</span>'
        '</span>'
        '<span class="card-body">'
        '<span class="card-top">'
        '<span class="card-time">' + ICON_CLOCK + '<span>' + esc(ev["Horaire"]) + '</span></span>'
        '<span class="card-parcours">' + esc(ev["Parcours thématique"]) + '</span>'
        '</span>'
        '<h3 class="card-title">' + esc(ev["Titre optimisé"]) + '</h3>'
        '<p class="card-hook">' + esc(ev["Accroche courte"]) + '</p>'
        '<span class="card-foot">'
        '<span class="card-place">' + ICON_PIN + '<span>' + esc(ev["Lieu"]) + '</span></span>'
        '<span class="card-arrow" aria-hidden="true">&rarr;</span>'
        '</span>'
        '</span>'
        '</a>'
    )


# ---------------------------------------------------------------------------
# Page : programme/<slug>.html
# ---------------------------------------------------------------------------

def render_event(ev, prev_ev, next_ev):
    paras = paragraphs(ev["Description complète"])
    para_html = "".join("<p>" + esc_attr_to_text(p) + "</p>" for p in paras) \
        or "<p>" + esc(ev["Accroche courte"]) + "</p>"

    discover_items = split_lines(ev["Ce que vous allez découvrir"])
    discover_html = ""
    if discover_items:
        discover_html = (
            '<section class="event-block">'
            '<h2>Ce que vous allez découvrir</h2>'
            '<ul class="discover-list">'
            + "".join("<li>" + esc(i) + "</li>" for i in discover_items)
            + '</ul></section>'
        )

    audience_html = ""
    if ev["Pour qui ?"]:
        audience_html = (
            '<section class="event-block audience">'
            '<h2>Pour qui ?</h2>'
            '<p>' + esc(ev["Pour qui ?"]) + '</p>'
            '</section>'
        )

    facts = []
    for label, key in [("Date", "Date"), ("Horaire", "Horaire"),
                       ("Lieu", "Lieu"), ("Tarif et accès", "Tarif / Accès"),
                       ("Inscription", "Inscription"),
                       ("Intervenant(s)", "Intervenant(s)")]:
        val = ev.get(key, "")
        if val:
            facts.append('<div class="fact"><dt>' + esc(label) + '</dt><dd>'
                         + esc(val) + '</dd></div>')
    facts_html = "".join(facts)

    # Navigation chronologique precedent / suivant.
    nav_parts = ['<nav class="event-nav" aria-label="Navigation entre événements">']
    if prev_ev:
        nav_parts.append(
            '<a class="event-nav-link prev" href="' + esc_attr(page_name(prev_ev)) + '">'
            '<span class="event-nav-dir">Précédent</span>'
            '<span class="event-nav-title">' + esc(prev_ev["Titre optimisé"]) + '</span></a>')
    else:
        nav_parts.append('<span class="event-nav-link disabled"></span>')
    if next_ev:
        nav_parts.append(
            '<a class="event-nav-link next" href="' + esc_attr(page_name(next_ev)) + '">'
            '<span class="event-nav-dir">Suivant</span>'
            '<span class="event-nav-title">' + esc(next_ev["Titre optimisé"]) + '</span></a>')
    else:
        nav_parts.append('<span class="event-nav-link disabled"></span>')
    nav_parts.append('</nav>')
    nav_html = "".join(nav_parts)

    keywords = ev["Mots-clés SEO"] or (
        ev["Catégorie"] + ", " + ev["Parcours thématique"] + ", REC 2026, Strasbourg")
    meta_title = ev["Meta title"] or (ev["Titre optimisé"] + " | REC! 2026")
    meta_desc = ev["Meta description"] or ev["Accroche courte"]
    page_url = (BASE_URL.rstrip("/") + "/programme/" + page_name(ev)) if BASE_URL else ""
    image_url = (BASE_URL.rstrip("/") + "/assets/" + EVENTS_IMG_SUBDIR + "/"
                 + event_image_file(ev)) if BASE_URL else ""

    head = build_head(
        title=meta_title,
        description=meta_desc,
        keywords=keywords,
        prefix="../",
        og_type="article",
        page_url=page_url,
        image_url=image_url,
    )

    img = event_image_src(ev, "../")
    alt = "Visuel de l'événement : " + ev["Titre optimisé"]
    hero = (
        '<section class="event-hero">'
        + aurora_section()
        + '<div class="wrap event-hero-grid">'
        '<div class="event-hero-text">'
        '<p class="crumb"><a href="../index.html">Accueil</a>'
        '<span aria-hidden="true"> / </span>'
        '<a href="../index.html#programme">Programme</a></p>'
        '<span class="event-tags">'
        '<span class="tag tag-cat">' + esc(ev["Catégorie"]) + '</span>'
        '<span class="tag tag-parcours">' + esc(ev["Parcours thématique"]) + '</span>'
        '</span>'
        '<h1 class="event-title">' + esc(ev["Titre optimisé"]) + '</h1>'
        '<p class="event-hook">' + esc(ev["Accroche courte"]) + '</p>'
        '<ul class="event-quick">'
        '<li>' + esc(ev["Date"]) + '</li>'
        '<li>' + esc(ev["Horaire"]) + '</li>'
        '<li>' + esc(ev["Lieu"]) + '</li>'
        '</ul>'
        '</div>'
        '<figure class="event-hero-media">'
        '<img src="' + esc_attr(img) + '" alt="' + esc_attr(alt) + '" '
        'width="' + str(IMG_W) + '" height="' + str(IMG_H) + '">'
        '</figure>'
        '</div>'
        '</section>'
    )

    article = (
        '<section class="section section-light">'
        + aurora_section()
        + '<div class="wrap event-layout">'
        '<article class="event-main">'
        '<section class="event-block"><h2>À propos</h2>' + para_html + '</section>'
        + discover_html + audience_html
        + nav_html
        + '</article>'
        '<aside class="event-aside">'
        '<div class="fiche">'
        '<p class="fiche-title">Fiche pratique</p>'
        '<dl class="fiche-facts">' + facts_html + '</dl>'
        '<a class="btn btn-accent fiche-cta" href="../index.html#programme">'
        'Retour au programme</a>'
        '</div>'
        '</aside>'
        '</div>'
        '</section>'
    )

    body = (header("../") + '<main id="contenu">' + hero + article + '</main>'
            + footer("../") + menu_script() + motion_script() + translate_block())

    return ("<!DOCTYPE html>\n<html lang=\"fr\">\n<head>\n" + head
            + "\n</head>\n<body>\n" + body + "\n</body>\n</html>\n")


# ---------------------------------------------------------------------------
# <head> partage et balises SEO / Open Graph
# ---------------------------------------------------------------------------

def build_head(title, description, keywords, prefix, og_type, page_url,
               image_url=""):
    parts = [
        '<meta charset="utf-8">',
        '<meta name="viewport" content="width=device-width, initial-scale=1">',
        # Marque la disponibilite de JS au plus tot (revelations au scroll).
        '<script>document.documentElement.classList.add(\'js\');</script>',
        '<title>' + esc(title) + '</title>',
        '<meta name="description" content="' + esc_attr(description) + '">',
        '<meta name="keywords" content="' + esc_attr(keywords) + '">',
        '<meta name="author" content="ACCRO Grand Est">',
        '<meta name="theme-color" content="#3F12FC">',
        # Open Graph
        '<meta property="og:type" content="' + og_type + '">',
        '<meta property="og:site_name" content="REC! 2026">',
        '<meta property="og:locale" content="fr_FR">',
        '<meta property="og:title" content="' + esc_attr(title) + '">',
        '<meta property="og:description" content="' + esc_attr(description) + '">',
        # Twitter
        '<meta name="twitter:card" content="summary_large_image">',
        '<meta name="twitter:title" content="' + esc_attr(title) + '">',
        '<meta name="twitter:description" content="' + esc_attr(description) + '">',
    ]
    if page_url:
        parts.append('<meta property="og:url" content="' + esc_attr(page_url) + '">')
        parts.append('<link rel="canonical" href="' + esc_attr(page_url) + '">')
    if image_url:
        # Visuel portrait (4:5) : ideal pour le partage facebook / instagram / x.
        parts.append('<meta property="og:image" content="' + esc_attr(image_url) + '">')
        parts.append('<meta property="og:image:width" content="' + str(IMG_W) + '">')
        parts.append('<meta property="og:image:height" content="' + str(IMG_H) + '">')
        parts.append('<meta name="twitter:image" content="' + esc_attr(image_url) + '">')
    parts += [
        '<link rel="preconnect" href="https://fonts.googleapis.com">',
        '<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>',
        # Office Code Pro n'est pas libre : Space Mono sert de substitut monospace.
        # Montserrat (geometrique sans) sert de substitut a Gotham, reserve au logo.
        '<link rel="stylesheet" href="https://fonts.googleapis.com/css2?'
        'family=Montserrat:wght@500;700;800&'
        'family=Space+Mono:ital,wght@0,400;0,700;1,400;1,700&display=swap">',
        '<link rel="stylesheet" href="' + prefix + 'assets/style.css">',
    ]
    return "\n".join(parts)


# ---------------------------------------------------------------------------
# Utilitaires de texte
# ---------------------------------------------------------------------------

def unique_in_order(values):
    seen = []
    for v in values:
        v = (v or "").strip()
        if v and v not in seen:
            seen.append(v)
    return seen


def split_lines(text):
    """Decoupe un champ multi-lignes en items non vides."""
    if not text:
        return []
    return [ln.strip(" -\t") for ln in re.split(r"[\r\n]+", text) if ln.strip(" -\t")]


def paragraphs(text):
    """Decoupe une description en paragraphes (lignes vides ou simples sauts)."""
    if not text:
        return []
    blocks = re.split(r"\n\s*\n", text)
    if len(blocks) == 1:
        blocks = re.split(r"[\r\n]+", text)
    return [b.strip() for b in blocks if b.strip()]


def esc_attr_to_text(value):
    """Alias d'echappement HTML pour le corps de texte des paragraphes."""
    return esc(value)


# ---------------------------------------------------------------------------
# Traduction automatique FR / EN / DE (Google Translate, declenche par boutons)
# ---------------------------------------------------------------------------

def translate_block():
    """Widget Google Translate cache + logique des boutons FR / EN / DE.

    Le francais est la langue source (FR par defaut). Cliquer EN ou DE traduit
    automatiquement TOUT le site ; FR restaure l'original. Le choix est memorise
    via le cookie googtrans et conserve d'une page a l'autre.
    """
    return (
        '<div id="google_translate_element" aria-hidden="true"></div>'
        '<script>'
        'function googleTranslateElementInit(){'
        'new google.translate.TranslateElement('
        '{pageLanguage:"fr",includedLanguages:"fr,en,de",autoDisplay:false},'
        '"google_translate_element");}'
        '</script>'
        '<script src="https://translate.google.com/translate_a/element.js'
        '?cb=googleTranslateElementInit"></script>'
        """<script>
(function () {
  'use strict';
  function host() { return location.hostname; }
  function readLang() {
    var m = document.cookie.match(/googtrans=\\/[a-z]{2}\\/([a-z]{2})/i);
    return m ? m[1].toLowerCase() : 'fr';
  }
  function clearCookie() {
    var ex = '; path=/; expires=Thu, 01 Jan 1970 00:00:00 GMT';
    document.cookie = 'googtrans=' + ex;
    document.cookie = 'googtrans=' + ex + '; domain=.' + host();
    document.cookie = 'googtrans=' + ex + '; domain=' + host();
  }
  function setLang(lang) {
    clearCookie();
    if (lang !== 'fr') {
      var v = 'googtrans=/fr/' + lang + '; path=/';
      document.cookie = v;
      document.cookie = v + '; domain=.' + host();
    }
    location.reload();
  }
  function mark(lang) {
    Array.prototype.forEach.call(document.querySelectorAll('.lang-btn'), function (b) {
      var on = b.getAttribute('data-lang') === lang;
      b.classList.toggle('is-active', on);
      b.setAttribute('aria-pressed', on ? 'true' : 'false');
    });
  }
  Array.prototype.forEach.call(document.querySelectorAll('.lang-btn'), function (b) {
    b.addEventListener('click', function () { setLang(b.getAttribute('data-lang')); });
  });
  mark(readLang());
})();
</script>"""
    )


# ---------------------------------------------------------------------------
# Script vanilla du filtrage (page index)
# ---------------------------------------------------------------------------

def menu_script():
    """Menu mobile partage par toutes les pages (accueil et fiches)."""
    return """<script>
(function () {
  'use strict';
  var toggle = document.querySelector('.nav-toggle');
  var nav = document.getElementById('nav-menu');
  if (!toggle || !nav) { return; }
  function setOpen(open) {
    document.body.classList.toggle('nav-open', open);
    toggle.setAttribute('aria-expanded', open ? 'true' : 'false');
    toggle.setAttribute('aria-label', open ? 'Fermer le menu' : 'Ouvrir le menu');
  }
  toggle.addEventListener('click', function () {
    setOpen(!document.body.classList.contains('nav-open'));
  });
  nav.addEventListener('click', function (e) {
    if (e.target.tagName === 'A') { setOpen(false); }
  });
  document.addEventListener('keydown', function (e) {
    if ((e.key === 'Escape' || e.key === 'Esc')
        && document.body.classList.contains('nav-open')) {
      setOpen(false);
      toggle.focus();
    }
  });

  // Sommaire (recap de navigation) : ouverture / fermeture du panneau.
  var sBtn = document.getElementById('summary-toggle');
  var sPanel = document.getElementById('summary-panel');
  if (sBtn && sPanel) {
    var openSummary = function () {
      sPanel.hidden = false;
      requestAnimationFrame(function () {
        document.body.classList.add('summary-open');
      });
      sBtn.setAttribute('aria-expanded', 'true');
      var c = sPanel.querySelector('.summary-close');
      if (c) { c.focus(); }
    };
    var closeSummary = function () {
      document.body.classList.remove('summary-open');
      sBtn.setAttribute('aria-expanded', 'false');
      window.setTimeout(function () { sPanel.hidden = true; }, 300);
    };
    sBtn.addEventListener('click', function () {
      if (sPanel.hidden) { openSummary(); } else { closeSummary(); sBtn.focus(); }
    });
    sPanel.addEventListener('click', function (e) {
      if (e.target.closest('[data-summary-close]') || e.target.closest('.summary-link')
          || e.target.closest('.summary-sub')) {
        closeSummary();
      }
    });
    document.addEventListener('keydown', function (e) {
      if ((e.key === 'Escape' || e.key === 'Esc')
          && document.body.classList.contains('summary-open')) {
        closeSummary();
        sBtn.focus();
      }
    });
  }
})();
</script>"""


def motion_script():
    """Animations UX partagees : header dynamique et revelations au scroll."""
    return """<script>
(function () {
  'use strict';
  var reduce = window.matchMedia
    && window.matchMedia('(prefers-reduced-motion: reduce)').matches;

  // Header : etat 'scrolled' (ombre + logo reduit).
  var header = document.querySelector('.site-header');
  if (header) {
    var onScroll = function () {
      header.classList.toggle('scrolled', window.scrollY > 24);
    };
    onScroll();
    window.addEventListener('scroll', onScroll, { passive: true });
  }

  var reveals = Array.prototype.slice.call(document.querySelectorAll('.reveal'));
  if (!reveals.length) { return; }

  if (reduce || !('IntersectionObserver' in window)) {
    reveals.forEach(function (el) { el.classList.add('is-visible'); });
    return;
  }

  // Hero : apparition en cascade au chargement.
  var hero = document.querySelector('.hero');
  var heroReveals = hero
    ? Array.prototype.slice.call(hero.querySelectorAll('.reveal')) : [];
  heroReveals.forEach(function (el, i) {
    el.style.transitionDelay = (i * 0.09) + 's';
  });
  requestAnimationFrame(function () {
    heroReveals.forEach(function (el) { el.classList.add('is-visible'); });
  });
  // Filet de securite : le hero reste visible meme si rAF ne se declenche pas.
  window.setTimeout(function () {
    heroReveals.forEach(function (el) { el.classList.add('is-visible'); });
  }, 1200);

  // Reste de la page : revelation a l'entree dans le viewport.
  var io = new IntersectionObserver(function (entries) {
    entries.forEach(function (en) {
      if (en.isIntersecting) {
        en.target.classList.add('is-visible');
        io.unobserve(en.target);
      }
    });
  }, { rootMargin: '0px 0px -8% 0px', threshold: 0.08 });

  reveals.forEach(function (el) {
    if (heroReveals.indexOf(el) === -1) { io.observe(el); }
  });
})();
</script>"""


def index_script():
    return """<script>
(function () {
  'use strict';

  // --- Navigation du programme : onglets par temps fort + affinage ---
  var tabs = Array.prototype.slice.call(document.querySelectorAll('.temps-tab'));
  var groups = Array.prototype.slice.call(document.querySelectorAll('.day-group'));
  var fCat = document.getElementById('f-cat');
  var fParc = document.getElementById('f-parcours');
  var reset = document.getElementById('f-reset');
  var count = document.getElementById('result-count');
  var empty = document.getElementById('no-result');
  var dDates = document.querySelector('#temps-desc .td-dates');
  var dPublic = document.querySelector('#temps-desc .td-public');
  var activeTemps = '';

  // Lecture / ecriture de la valeur d'un menu deroulant personnalise.
  var ddVal = function (dd) { return dd ? dd.getAttribute('data-value') : ''; };
  var ddSet = function (dd, value) {
    if (!dd) { return; }
    var opts = dd.querySelectorAll('.cselect-opt');
    var match = null;
    Array.prototype.forEach.call(opts, function (o) {
      if (o.getAttribute('data-value') === value) { match = o; }
    });
    if (!match) { match = opts[0]; value = ''; }
    dd.setAttribute('data-value', value);
    dd.querySelector('.cselect-value').textContent = match.textContent;
    Array.prototype.forEach.call(opts, function (o) {
      var on = o === match;
      o.classList.toggle('is-active', on);
      o.setAttribute('aria-selected', on ? 'true' : 'false');
    });
  };

  if (groups.length) {
    var apply = function () {
      var c = ddVal(fCat);
      var p = ddVal(fParc);
      var visible = 0;
      groups.forEach(function (g) {
        var tempsOk = (!activeTemps || g.getAttribute('data-temps') === activeTemps);
        var shown = 0;
        Array.prototype.forEach.call(g.querySelectorAll('.card'), function (card) {
          var ok = tempsOk
            && (!c || card.getAttribute('data-cat') === c)
            && (!p || card.getAttribute('data-parcours') === p);
          card.hidden = !ok;
          if (ok) { shown++; visible++; }
        });
        g.hidden = !(tempsOk && shown > 0);
      });
      if (count) {
        count.textContent = visible + ' rendez-vous'
          + (visible > 1 ? '' : '') + (activeTemps ? ' sur ce temps fort.' : '.');
      }
      if (empty) { empty.hidden = visible !== 0; }
    };

    var setTemps = function (key, tab) {
      activeTemps = key || '';
      tabs.forEach(function (t) {
        var on = t === tab;
        t.classList.toggle('is-active', on);
        t.setAttribute('aria-pressed', on ? 'true' : 'false');
      });
      if (tab && dDates && dPublic) {
        dDates.textContent = tab.getAttribute('data-dates') || '';
        dPublic.textContent = tab.getAttribute('data-public') || '';
      }
      apply();
    };

    tabs.forEach(function (tab) {
      tab.addEventListener('click', function () {
        setTemps(tab.getAttribute('data-temps'), tab);
      });
    });

    // Menus deroulants personnalises : ouverture, fermeture, selection.
    var closeAllDD = function () {
      Array.prototype.forEach.call(document.querySelectorAll('.cselect.open'),
        function (dd) {
          dd.classList.remove('open');
          dd.querySelector('.cselect-list').hidden = true;
          dd.querySelector('.cselect-btn').setAttribute('aria-expanded', 'false');
        });
    };
    Array.prototype.forEach.call(document.querySelectorAll('.cselect'), function (dd) {
      var btn = dd.querySelector('.cselect-btn');
      var list = dd.querySelector('.cselect-list');
      btn.addEventListener('click', function (e) {
        e.stopPropagation();
        var wasOpen = dd.classList.contains('open');
        closeAllDD();
        if (!wasOpen) {
          dd.classList.add('open');
          list.hidden = false;
          btn.setAttribute('aria-expanded', 'true');
        }
      });
      list.addEventListener('click', function (e) {
        var opt = e.target.closest('.cselect-opt');
        if (!opt) { return; }
        ddSet(dd, opt.getAttribute('data-value'));
        closeAllDD();
        apply();
      });
    });
    document.addEventListener('click', closeAllDD);
    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape' || e.key === 'Esc') { closeAllDD(); }
    });

    if (reset) {
      reset.addEventListener('click', function () {
        ddSet(fCat, '');
        ddSet(fParc, '');
        setTemps('', tabs[0]);
      });
    }

    // Liens temps forts (hero + sommaire) : activent l'onglet correspondant.
    Array.prototype.forEach.call(
      document.querySelectorAll('.temps-step[data-temps], .summary-sub[data-temps]'),
      function (step) {
        step.addEventListener('click', function () {
          var key = step.getAttribute('data-temps');
          var tab = tabs.filter(function (t) {
            return t.getAttribute('data-temps') === key;
          })[0];
          if (tab) { setTemps(key, tab); }
        });
      });

    // Frise defilante : clic sur un parcours -> filtre tout le programme.
    Array.prototype.forEach.call(
      document.querySelectorAll('.m-chip[data-parcours]'), function (chip) {
        chip.addEventListener('click', function () {
          ddSet(fParc, chip.getAttribute('data-parcours'));
          setTemps('', tabs[0]);
          var prog = document.getElementById('agenda');
          if (prog && prog.scrollIntoView) {
            prog.scrollIntoView({ behavior: 'smooth', block: 'start' });
          }
        });
      });

    apply();
  }

  // Scrollspy : indique la section courante dans la navigation (aria-current).
  var navLinks = Array.prototype.slice.call(
    document.querySelectorAll('#nav-menu a[href*="#"]:not(.nav-cta)'));
  var map = {};
  navLinks.forEach(function (a) {
    var id = (a.getAttribute('href') || '').split('#')[1];
    if (id && document.getElementById(id)) { map[id] = a; }
  });
  if (Object.keys(map).length && 'IntersectionObserver' in window) {
    var obs = new IntersectionObserver(function (entries) {
      entries.forEach(function (en) {
        if (en.isIntersecting) {
          navLinks.forEach(function (a) { a.removeAttribute('aria-current'); });
          map[en.target.id].setAttribute('aria-current', 'true');
        }
      });
    }, { rootMargin: '-50% 0px -50% 0px' });
    Object.keys(map).forEach(function (id) {
      obs.observe(document.getElementById(id));
    });
  }
})();
</script>"""


# ---------------------------------------------------------------------------
# Feuille de style (charte Marion Barats)
# ---------------------------------------------------------------------------

def render_css():
    return CSS.replace("__GRAIN__", GRAIN_URI)


CSS = r""":root {
  /* Bichromie stricte de la charte REC! */
  --blue: #3F12FC;   /* Bleu Glowing */
  --orange: #FF5C00; /* Orange (aplats / visuels / decor, non textuel) */
  /* Variantes accessibles WCAG AA de l'orange, derivees de la charte : */
  --orange-text: #FF5C00; /* Orange plein de la charte pour les boutons (CTA, reafficher) */
  --orange-soft: #FFC2A0; /* Orange accent sur fond bleu : 4.98:1 sur --blue */
  --white: #ffffff;
  --ink: #3F12FC;    /* Encre bleue sur fond clair */
  --paper: #ffffff;
  --paper-soft: #f4f2ff; /* Voile bleute tres leger pour la respiration */
  --mono: "Office Code Pro", "Space Mono", "Courier New", monospace;
  /* Substitut de Gotham, RESERVE au logo REC! (logotype + baseline). */
  --display: "Montserrat", "Helvetica Neue", Arial, sans-serif;
  --maxw: 1180px;
  --gutter: clamp(20px, 5vw, 56px);
  --ease-out: cubic-bezier(0.16, 1, 0.3, 1);
}

* { box-sizing: border-box; }

html { scroll-behavior: smooth; }

body {
  margin: 0;
  font-family: var(--mono);
  font-size: 16px;
  line-height: 1.6;
  color: var(--white);
  background: var(--blue);
  -webkit-font-smoothing: antialiased;
  font-variant-numeric: tabular-nums; /* horaires et dates alignes, pas de saut */
}

/* Lien d'evitement clavier / lecteur d'ecran */
.skip-link {
  position: absolute;
  left: -9999px;
  top: 0;
  z-index: 1000;
  background: var(--blue);
  color: var(--white);
  padding: 12px 18px;
  text-decoration: none;
  text-transform: uppercase;
  font-size: 0.8rem;
  letter-spacing: 0.05em;
  font-weight: 700;
}
.skip-link:focus { left: 8px; top: 8px; }

@media (prefers-reduced-motion: reduce) {
  html { scroll-behavior: auto; }
  * { animation: none !important; transition: none !important; }
  /* Le contenu anime au scroll reste pleinement visible. */
  .reveal { opacity: 1 !important; transform: none !important; }
  .aurora-blob { animation: none !important; }
}

a { color: inherit; }

img { max-width: 100%; display: block; }

.wrap {
  width: 100%;
  max-width: var(--maxw);
  margin: 0 auto;
  padding: 0 var(--gutter);
}

.measure { max-width: 70ch; }

/* ------------------------------------------------------------------ */
/* Decor : blobs organiques flous + trame de points modulaire          */
/* ------------------------------------------------------------------ */
.decor {
  position: absolute;
  inset: 0;
  overflow: hidden;
  pointer-events: none;
  z-index: 0;
}
.blob {
  position: absolute;
  width: 46vw;
  height: 46vw;
  max-width: 560px;
  max-height: 560px;
  border-radius: 48% 52% 60% 40% / 50% 44% 56% 50%;
  filter: blur(60px);
  opacity: 0.55;
  animation: float 22s ease-in-out infinite;
}
/* Formes organiques orange (couleur opposee au fond bleu), degrade vers transparence. */
.blob-a { top: -8%; right: -6%; background: radial-gradient(circle at 30% 30%, var(--orange) 0%, var(--orange) 22%, transparent 72%); }
.blob-b { bottom: -12%; left: -8%; background: radial-gradient(circle at 60% 40%, var(--orange) 0%, var(--orange) 22%, transparent 72%); animation-delay: -8s; }

@keyframes float {
  0%, 100% { transform: translate(0, 0) scale(1); }
  50% { transform: translate(2%, 3%) scale(1.08); }
}

.dots {
  position: absolute;
  inset: 0;
  background-image: radial-gradient(currentColor 1.4px, transparent 1.4px);
  background-size: 26px 26px;
  opacity: 0.16;
  color: var(--white);
}

/* ------------------------------------------------------------------ */
/* Fond aurora granuleux facon affiche (duotone bleu / orange + grain) */
/* ------------------------------------------------------------------ */
.aurora { position: absolute; inset: 0; overflow: hidden; pointer-events: none; z-index: 0; background: var(--blue); }
.aurora-blob {
  position: absolute;
  border-radius: 50%;
  filter: blur(64px);
  will-change: transform;
  mix-blend-mode: normal;
}
/* Gros blobs orange et bleus qui derivent lentement, comme l'aplat de l'affiche.
   Le coeur du halo est un aplat plein de l'orange charte #FF5C00 (var --orange). */
.aurora-blob.a1 { width: 60vw; height: 60vw; top: -16%; left: -10%; background: radial-gradient(circle at 40% 40%, var(--orange) 0%, var(--orange) 24%, rgba(255,92,0,0) 70%); opacity: 1; animation: drift1 26s ease-in-out infinite; }
.aurora-blob.a2 { width: 52vw; height: 52vw; top: 6%; right: -12%; background: radial-gradient(circle at 50% 50%, var(--orange) 0%, var(--orange) 22%, rgba(255,92,0,0) 68%); opacity: 1; animation: drift2 32s ease-in-out infinite; }
.aurora-blob.a3 { width: 48vw; height: 48vw; bottom: -18%; left: 18%; background: radial-gradient(circle at 50% 50%, var(--orange) 0%, var(--orange) 22%, rgba(255,92,0,0) 66%); opacity: 1; animation: drift3 29s ease-in-out infinite; }
.aurora-blob.a4 { width: 40vw; height: 40vw; top: 32%; left: 30%; background: radial-gradient(circle at 50% 50%, #5a2bff 0%, rgba(90,43,255,0) 66%); opacity: 0.8; animation: drift2 36s ease-in-out infinite reverse; }
.aurora-blob.a5 { width: 44vw; height: 44vw; bottom: -10%; right: 8%; background: radial-gradient(circle at 50% 50%, #2c0bb8 0%, rgba(44,11,184,0) 66%); opacity: 0.75; animation: drift1 34s ease-in-out infinite reverse; }
.aurora-grain {
  position: absolute;
  inset: -20%;
  background-image: url("__GRAIN__");
  background-repeat: repeat;
  opacity: 0.38;
  mix-blend-mode: soft-light;
  animation: grain 6s steps(6) infinite;
}
@keyframes drift1 { 0%,100% { transform: translate(0,0) scale(1); } 50% { transform: translate(6%, 5%) scale(1.12); } }
@keyframes drift2 { 0%,100% { transform: translate(0,0) scale(1); } 50% { transform: translate(-7%, 4%) scale(1.1); } }
@keyframes drift3 { 0%,100% { transform: translate(0,0) scale(1.05); } 50% { transform: translate(5%, -6%) scale(0.95); } }
@keyframes grain {
  0% { transform: translate(0, 0); }
  20% { transform: translate(-4%, 3%); }
  40% { transform: translate(3%, -4%); }
  60% { transform: translate(-3%, -3%); }
  80% { transform: translate(4%, 2%); }
  100% { transform: translate(0, 0); }
}

/* Variante douce de l'aurora : meme style granuleux que le hero, applique aux
   sections (a propos, programme, infos) et au footer. Halos orange peripheriques
   et attenues + grain statique : le texte blanc reste lisible, sans cout de perf. */
.aurora-soft .aurora-blob { animation: none; opacity: 0.34; }
.aurora-soft .aurora-blob.a1 { background: radial-gradient(circle at 40% 40%, var(--orange) 0%, rgba(255,92,0,0) 60%); }
.aurora-soft .aurora-blob.a3 { background: radial-gradient(circle at 50% 50%, var(--orange) 0%, rgba(255,92,0,0) 58%); }
.aurora-soft .aurora-blob.a4 { opacity: 0.5; }
.aurora-soft .aurora-grain { animation: none; opacity: 0.3; }

/* ------------------------------------------------------------------ */
/* Revelations au scroll (motion UX) : opacite + glissement                */
/* ------------------------------------------------------------------ */
/* L'etat masque ne s'applique que si JavaScript est actif (classe .js sur
   <html>), pour que le contenu reste visible sans JS. */
.js .reveal { opacity: 0; transform: translateY(26px); transition: opacity 0.7s var(--ease-out), transform 0.7s var(--ease-out); }
.js .reveal.is-visible { opacity: 1; transform: none; }

/* ------------------------------------------------------------------ */
/* Logo                                                                 */
/* ------------------------------------------------------------------ */
.logo { text-decoration: none; display: inline-flex; flex-direction: column; line-height: 1; flex: none; }
/* Logo ACCRO (image blanche) dans l'en-tete. */
.logo-accro { height: clamp(26px, 4vw, 36px); width: auto; display: block; }
.site-header.scrolled .logo-accro { height: clamp(24px, 3.4vw, 30px); transition: height 0.3s var(--ease-out); }
/* Logo REC! : principalement en blanc (charte). Substitut Gotham. */
.logo-mark {
  font-family: var(--display);
  font-weight: 800;
  font-size: 1.6rem;
  letter-spacing: 0.005em;
  text-transform: uppercase;
  color: var(--white);
}
.logo-mark.big { font-size: clamp(2.4rem, 8vw, 4rem); color: var(--white); }
.logo-bang { color: var(--orange); }
.logo-base {
  font-family: var(--display);
  font-weight: 500;
  font-size: 0.58rem;
  letter-spacing: 0.04em;
  text-transform: uppercase;
  margin-top: 5px;
  max-width: 24ch;
  color: var(--white);
  opacity: 0.9;
}

/* ------------------------------------------------------------------ */
/* En-tete sticky                                                       */
/* ------------------------------------------------------------------ */
.site-header {
  position: sticky;
  top: 0;
  z-index: 100;
  background: var(--blue);
  border-bottom: 2px solid var(--orange);
  transition: box-shadow 0.3s ease, border-color 0.3s ease;
}
/* Au defilement : ombre portee discrete et logo legerement reduit. */
.site-header.scrolled { box-shadow: 0 8px 28px rgba(0, 0, 0, 0.28); }
.header-inner {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
  min-height: 76px;
  transition: min-height 0.3s var(--ease-out);
}
.site-header.scrolled .header-inner { min-height: 62px; }
.site-header.scrolled .logo-mark { font-size: 1.35rem; transition: font-size 0.3s var(--ease-out); }
.site-header.scrolled .logo-base { opacity: 0; max-height: 0; margin-top: 0; overflow: hidden; transition: opacity 0.2s ease; }
.nav { display: flex; align-items: center; gap: clamp(14px, 2.4vw, 30px); }
.nav a {
  text-decoration: none;
  text-transform: uppercase;
  font-size: 0.78rem;
  letter-spacing: 0.05em;
  color: var(--white);
  padding: 8px 2px;
  border-bottom: 2px solid transparent;
  transition: border-color 0.2s ease, color 0.2s ease;
}
.nav a:hover, .nav a:focus-visible { border-color: var(--orange); }
.nav a[aria-current="true"] { border-color: var(--orange); font-weight: 700; }
.nav-cta {
  background: var(--orange);
  color: var(--white) !important;
  padding: 10px 18px !important;
  border: 0 !important;
  font-weight: 700;
}
.nav-cta:hover { background: var(--white); color: var(--blue) !important; }

.nav-toggle {
  display: none;
  width: 48px; height: 48px;
  background: none; border: 2px solid var(--white);
  cursor: pointer; padding: 0;
  flex-direction: column; align-items: center; justify-content: center; gap: 5px;
}
.nav-toggle span { display: block; width: 22px; height: 2px; background: var(--white); transition: transform 0.2s ease, opacity 0.2s ease; }

/* Groupe de droite : navigation + selecteur de langue + bouton menu. */
.header-end { display: flex; align-items: center; gap: clamp(14px, 2.4vw, 26px); margin-left: auto; }
/* Selecteur de langue FR / EN / DE. */
.lang-switch { display: flex; border: 2px solid var(--white); flex: none; }
.lang-btn {
  font-family: var(--mono);
  font-weight: 700;
  font-size: 0.72rem;
  letter-spacing: 0.04em;
  color: var(--white);
  background: transparent;
  border: 0;
  border-right: 1px solid rgba(255, 255, 255, 0.4);
  padding: 8px 9px;
  min-width: 36px;
  min-height: 38px;
  cursor: pointer;
  transition: background 0.2s ease, color 0.2s ease;
}
.lang-btn:last-child { border-right: 0; }
.lang-btn:hover { background: rgba(255, 255, 255, 0.14); }
.lang-btn.is-active { background: var(--orange); color: var(--white); }

/* Masquage du bandeau et des artefacts Google Translate (widget custom). */
#google_translate_element, .goog-te-gadget, .goog-te-banner-frame,
.goog-te-balloon-frame, #goog-gt-tt, .goog-tooltip { display: none !important; }
.goog-te-banner-frame.skiptranslate, iframe.skiptranslate { display: none !important; }
body { top: 0 !important; }
.goog-text-highlight { background: none !important; box-shadow: none !important; }
font[style] { background: transparent !important; box-shadow: none !important; }

/* ------------------------------------------------------------------ */
/* Bouton Sommaire (recap de navigation) + panneau lateral              */
/* ------------------------------------------------------------------ */
.summary-toggle {
  flex: none;
  display: inline-flex; align-items: center; justify-content: center;
  background: transparent;
  border: 2px solid var(--white);
  color: var(--white);
  width: 44px; height: 40px; padding: 0; cursor: pointer;
  transition: background 0.2s ease, border-color 0.2s ease;
}
.summary-toggle:hover, .summary-toggle:focus-visible { background: var(--orange); border-color: var(--orange); }
.summary-ic { flex: none; }

.summary-panel { position: fixed; inset: 0; z-index: 200; }
.summary-panel[hidden] { display: none; }
.summary-scrim { position: absolute; inset: 0; background: rgba(0, 0, 0, 0.5); opacity: 0; transition: opacity 0.3s ease; }
body.summary-open .summary-scrim { opacity: 1; }
.summary-inner {
  position: absolute; top: 0; left: 0; bottom: 0;
  width: min(440px, 90vw);
  background: var(--blue);
  border-right: 2px solid var(--orange);
  padding: clamp(22px, 4vw, 40px);
  display: flex; flex-direction: column; gap: 22px;
  overflow-y: auto;
  transform: translateX(-100%);
  transition: transform 0.34s var(--ease-out);
  box-shadow: 14px 0 44px rgba(0, 0, 0, 0.32);
}
body.summary-open .summary-inner { transform: none; }
.summary-head { display: flex; align-items: center; justify-content: space-between; gap: 16px; }
.summary-title { font-family: var(--mono); text-transform: uppercase; font-weight: 700; letter-spacing: 0.08em; font-size: 0.9rem; color: var(--orange-soft); margin: 0; }
.summary-close { background: transparent; border: 2px solid var(--white); color: var(--white); font-family: var(--mono); text-transform: uppercase; font-weight: 700; font-size: 0.72rem; letter-spacing: 0.04em; padding: 8px 14px; cursor: pointer; transition: background 0.2s ease, border-color 0.2s ease; }
.summary-close:hover, .summary-close:focus-visible { background: var(--orange); border-color: var(--orange); }
.summary-nav { display: flex; flex-direction: column; }
.summary-link { display: flex; align-items: baseline; gap: 14px; text-decoration: none; color: var(--white); font-family: var(--mono); text-transform: uppercase; font-weight: 700; font-size: clamp(1.15rem, 3vw, 1.5rem); letter-spacing: 0.01em; padding: 15px 0; border-bottom: 1px solid rgba(255, 255, 255, 0.16); transition: color 0.2s ease, padding-left 0.25s var(--ease-out); }
.summary-link:hover, .summary-link:focus-visible { color: var(--orange-soft); padding-left: 8px; }
.summary-num { font-size: 0.8rem; color: var(--orange-soft); }
.summary-subs { display: flex; flex-direction: column; padding: 4px 0 8px 34px; }
.summary-sub { text-decoration: none; color: var(--white); opacity: 0.88; font-size: 0.88rem; padding: 9px 0; border-bottom: 1px solid rgba(255, 255, 255, 0.1); transition: color 0.2s ease, opacity 0.2s ease, padding-left 0.2s ease; }
.summary-sub:hover, .summary-sub:focus-visible { color: var(--orange-soft); opacity: 1; padding-left: 6px; }
.summary-foot { margin-top: auto; }
.summary-foot .btn { width: 100%; text-align: center; }

/* ------------------------------------------------------------------ */
/* Boutons                                                              */
/* ------------------------------------------------------------------ */
.btn {
  position: relative;
  display: inline-block;
  overflow: hidden;
  z-index: 0;
  text-decoration: none;
  text-transform: uppercase;
  font-weight: 700;
  font-size: 0.82rem;
  letter-spacing: 0.05em;
  padding: 15px 26px;
  border: 2px solid currentColor;
  transition: transform 0.18s var(--ease-out), color 0.25s ease, box-shadow 0.25s ease;
}
.btn::before {
  content: "";
  position: absolute;
  inset: 0;
  background: var(--white);
  transform: scaleX(0);
  transform-origin: left center;
  transition: transform 0.4s var(--ease-out);
  z-index: -1;
}
.btn:hover { transform: translateY(-3px); box-shadow: 0 10px 0 -4px rgba(0,0,0,0.18); }
.btn:hover::before, .btn:focus-visible::before { transform: scaleX(1); }
.btn-accent { background: var(--orange-text); color: var(--white); border-color: var(--orange-text); }
.btn-accent:hover, .btn-accent:focus-visible { color: var(--orange-text); }
.btn-ghost { background: transparent; color: var(--white); border-color: var(--white); }
.btn-ghost:hover, .btn-ghost:focus-visible { color: var(--blue); }

/* ------------------------------------------------------------------ */
/* Hero facon affiche (masthead REC!, duotone granuleux)                */
/* ------------------------------------------------------------------ */
.hero {
  position: relative;
  background: var(--blue);
  color: var(--white);
  overflow: hidden;
}
.hero-inner {
  position: relative;
  z-index: 1;
  min-height: 100svh;
  display: flex;
  flex-direction: column;
  justify-content: center;
  /* Gouttiere horizontale conservee (sinon le contenu colle aux bords < 1180px). */
  padding: clamp(96px, 16vh, 200px) var(--gutter) clamp(72px, 12vh, 140px);
}
.hero-presente { display: flex; align-items: baseline; gap: 12px; margin: 0 0 clamp(20px, 4vw, 40px); }
.accro-mark { font-family: var(--display); font-weight: 700; font-size: 1.4rem; text-transform: lowercase; letter-spacing: -0.01em; }
.hero-presente-txt { font-style: italic; font-size: 0.95rem; opacity: 0.92; }
/* Logo officiel REC! blanc (remplace le texte du masthead). */
.hero-logo-wrap { margin: 0; max-width: min(720px, 92%); }
.hero-logo { width: 100%; height: auto; display: block; }
.hero-punch {
  font-size: clamp(1.05rem, 2.6vw, 1.7rem);
  margin: clamp(26px, 5vw, 52px) 0 0;
  max-width: 38ch;
}
/* Les 3 temps forts en timeline : progression transfrontalier > europeen > grand public. */
.hero-temps {
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: clamp(14px, 2vw, 26px);
  margin: clamp(32px, 5vw, 64px) 0 0;
  counter-reset: temps;
}
.temps-step {
  position: relative;
  display: flex;
  flex-direction: column;
  gap: 7px;
  text-decoration: none;
  color: var(--white);
  border-top: 3px solid var(--orange);
  padding: 16px 4px 14px;
  transition: background 0.3s ease, padding 0.3s var(--ease-out), border-color 0.3s ease;
}
/* Fleche de progression entre les etapes (cache sur la derniere). */
.temps-step::after {
  content: "";
  position: absolute;
  top: -3px;
  right: -1px;
  width: 0; height: 0;
  opacity: 0;
}
.temps-step:hover, .temps-step:focus-visible { background: rgba(255, 255, 255, 0.08); padding-left: 12px; }
.temps-num { font-family: var(--display); font-weight: 800; font-size: 1.1rem; color: var(--orange-soft); }
.temps-name { font-family: var(--mono); font-weight: 700; text-transform: uppercase; font-size: clamp(1.05rem, 2.4vw, 1.45rem); letter-spacing: 0.01em; line-height: 1.05; }
.temps-dates { font-weight: 700; font-size: clamp(0.95rem, 1.8vw, 1.15rem); }
.temps-desc { font-size: 0.84rem; line-height: 1.5; opacity: 0.92; }
.temps-go { margin-top: 4px; text-transform: uppercase; font-size: 0.72rem; letter-spacing: 0.06em; font-weight: 700; color: var(--orange-soft); }
/* Frise des lieux dans le hero (contenue, au-dessus des boutons). */
.hero-frise-label { text-transform: uppercase; letter-spacing: 0.1em; font-size: 0.78rem; font-weight: 700; color: var(--orange-soft); margin: clamp(28px, 4vw, 48px) 0 12px; }
.hero-frise { margin: 0; }
.hero-frise .marquee-track { animation-duration: 42s; }
/* Seconde frise : defilement en sens inverse de la premiere. */
.hero-frise-rev .marquee-track { animation-direction: reverse; }
.hero-actions { display: flex; flex-wrap: wrap; gap: 14px; margin: clamp(26px, 4vw, 48px) 0 0; }
.hero-scroll {
  position: absolute;
  left: var(--gutter);
  bottom: clamp(20px, 4vh, 40px);
  width: 22px;
  height: 38px;
  border: 2px solid rgba(255, 255, 255, 0.7);
  border-radius: 12px;
  display: block;
}
.hero-scroll-dot { position: absolute; left: 50%; top: 7px; width: 4px; height: 8px; margin-left: -2px; background: var(--white); border-radius: 2px; animation: scrolldot 1.8s var(--ease-out) infinite; }
@keyframes scrolldot { 0% { opacity: 0; transform: translateY(0); } 30% { opacity: 1; } 70% { opacity: 1; transform: translateY(12px); } 100% { opacity: 0; transform: translateY(14px); } }

/* ------------------------------------------------------------------ */
/* Sections generiques                                                  */
/* ------------------------------------------------------------------ */
/* Bichromie stricte : toutes les sections sont bleues, texte blanc. Une
   bordure orange superieure marque la separation (forme = couleur opposee). */
.section { position: relative; padding: clamp(56px, 9vw, 120px) 0; overflow: hidden; }
.section-light, .section-dark { background: var(--blue); color: var(--white); }
.section + .section { border-top: 2px solid var(--orange); }
.section > .wrap { position: relative; z-index: 1; }

.eyebrow { text-transform: uppercase; letter-spacing: 0.16em; font-size: 0.76rem; margin: 0 0 14px; color: var(--orange-soft); font-weight: 700; }
.eyebrow.on-dark { color: var(--orange-soft); }
.section-title { font-family: var(--mono); font-weight: 700; text-transform: uppercase; font-size: clamp(1.6rem, 4.2vw, 2.7rem); line-height: 1.1; margin: 0 0 24px; letter-spacing: 0.01em; color: var(--white); }
.section-title.on-dark, .section-intro.on-dark { color: var(--white); }
.section-intro { max-width: 56ch; margin: 0 0 40px; }
.on-dark { color: var(--white); }
.institutional { font-weight: 700; color: var(--orange-soft); margin-top: 32px; }

/* ------------------------------------------------------------------ */
/* Frises defilantes (parcours, lieux) : pastilles aux couleurs REC!    */
/* ------------------------------------------------------------------ */
.frise {
  position: relative;
  z-index: 1;
  overflow: hidden;
  /* Fondu des bords pour un defile elegant. */
  -webkit-mask-image: linear-gradient(90deg, transparent, #000 5%, #000 95%, transparent);
  mask-image: linear-gradient(90deg, transparent, #000 5%, #000 95%, transparent);
}
/* En bandeau pleine largeur (frise des parcours). */
.frise-band {
  background: var(--blue);
  border-top: 2px solid var(--orange);
  border-bottom: 2px solid var(--orange);
  padding: 16px 0;
}
.marquee-track {
  display: flex;
  align-items: center;
  gap: 14px;
  width: max-content;
  animation: marquee 52s linear infinite;
}
.frise:hover .marquee-track,
.frise:focus-within .marquee-track { animation-play-state: paused; }
/* Pastille REC! : contour orange, texte blanc (les boutons se remplissent au survol). */
.m-chip {
  flex: none;
  font-family: var(--mono);
  text-transform: uppercase;
  font-weight: 700;
  font-size: clamp(0.78rem, 1.5vw, 0.98rem);
  letter-spacing: 0.04em;
  color: var(--white);
  background: transparent;
  border: 2px solid var(--orange);
  padding: 8px 16px;
  white-space: nowrap;
}
.m-chip-btn { cursor: pointer; transition: background 0.2s ease, color 0.2s ease; }
.m-chip-btn:hover, .m-chip-btn:focus-visible { background: var(--orange); color: var(--white); }
@keyframes marquee { from { transform: translateX(0); } to { transform: translateX(-50%); } }

/* ------------------------------------------------------------------ */
/* Navigation du programme : onglets temps forts + descripteur + affinage */
/* ------------------------------------------------------------------ */
.temps-tabs {
  display: flex;
  flex-wrap: wrap;
  gap: 0;
  border: 2px solid var(--white);
  margin: 0 0 0;
}
.temps-tab {
  flex: 1 1 0;
  min-width: 150px;
  display: flex;
  align-items: baseline;
  justify-content: center;
  gap: 10px;
  font-family: var(--mono);
  font-weight: 700;
  text-transform: uppercase;
  font-size: clamp(0.8rem, 1.5vw, 0.96rem);
  letter-spacing: 0.03em;
  color: var(--white);
  background: transparent;
  border: 0;
  border-right: 2px solid rgba(255, 255, 255, 0.4);
  padding: 16px 14px;
  min-height: 56px;
  cursor: pointer;
  transition: background 0.2s ease, color 0.2s ease;
}
.temps-tab:last-child { border-right: 0; }
.temps-tab:hover { background: rgba(255, 255, 255, 0.1); }
.temps-tab.is-active { background: var(--orange); color: var(--white); }
.tab-count { font-size: 0.74rem; opacity: 0.85; font-weight: 700; }
.temps-tab.is-active .tab-count { opacity: 1; }
/* Descripteur du temps fort actif : dates + public concerne. */
.temps-descriptor {
  display: flex;
  flex-wrap: wrap;
  align-items: baseline;
  gap: 8px 18px;
  border: 2px solid var(--white);
  border-top: 0;
  padding: 14px 20px;
  margin: 0 0 22px;
}
.td-dates { font-weight: 700; text-transform: uppercase; letter-spacing: 0.04em; font-size: 0.9rem; color: var(--orange-soft); }
.td-public { font-size: 0.9rem; opacity: 0.95; }
.refine {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr)) auto auto;
  gap: 16px;
  align-items: end;
  margin-bottom: 30px;
}
.field { display: flex; flex-direction: column; gap: 8px; }
.field label { text-transform: uppercase; font-size: 0.72rem; letter-spacing: 0.08em; }

/* Menu deroulant personnalise (charte REC!) : bouton + liste stylee + scrollbar. */
.cselect { position: relative; }
.cselect-btn {
  width: 100%;
  display: flex; align-items: center; justify-content: space-between; gap: 10px;
  font-family: var(--mono); font-size: 0.92rem; text-align: left;
  background: var(--white); color: var(--blue);
  border: 2px solid var(--white);
  padding: 12px 14px; min-height: 48px; cursor: pointer;
}
.cselect-value { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.cselect-caret { flex: none; width: 0; height: 0; border-left: 5px solid transparent; border-right: 5px solid transparent; border-top: 6px solid var(--blue); transition: transform 0.2s ease; }
.cselect.open .cselect-caret { transform: rotate(180deg); }
.cselect-list {
  position: absolute; top: calc(100% + 4px); left: 0; right: 0; z-index: 60;
  margin: 0; padding: 0; list-style: none;
  background: var(--blue); border: 2px solid var(--orange);
  max-height: 320px; overflow-y: auto;
  box-shadow: 0 14px 34px rgba(0, 0, 0, 0.38);
  scrollbar-width: thin; scrollbar-color: var(--orange) var(--blue);
}
.cselect-list[hidden] { display: none; }
.cselect-opt {
  font-family: var(--mono); font-size: 0.88rem; color: var(--white);
  padding: 11px 14px; cursor: pointer;
  border-bottom: 1px solid rgba(255, 255, 255, 0.12);
  transition: background 0.15s ease, color 0.15s ease;
}
.cselect-opt:last-child { border-bottom: 0; }
.cselect-opt:hover { background: var(--orange); color: var(--white); }
.cselect-opt.is-active { background: rgba(255, 255, 255, 0.12); color: var(--orange-soft); }
/* Barre de defilement de la liste, aux couleurs REC! */
.cselect-list::-webkit-scrollbar { width: 10px; }
.cselect-list::-webkit-scrollbar-track { background: var(--blue); }
.cselect-list::-webkit-scrollbar-thumb { background: var(--orange); border: 2px solid var(--blue); }
.cselect-btn:focus-visible { outline: 3px solid var(--orange-soft); outline-offset: 2px; }
.btn-reset {
  font-family: var(--mono);
  text-transform: uppercase;
  font-size: 0.78rem;
  letter-spacing: 0.05em;
  font-weight: 700;
  padding: 13px 20px;
  min-height: 48px;
  background: var(--orange-text);
  color: var(--white);
  border: 2px solid var(--orange-text);
  cursor: pointer;
  transition: background 0.2s ease, color 0.2s ease;
}
.btn-reset:hover { background: var(--white); color: var(--orange-text); }
.result-count { align-self: center; text-transform: uppercase; font-size: 0.78rem; letter-spacing: 0.06em; margin: 0; font-weight: 700; color: var(--orange-soft); }
.no-result {
  border: 2px solid var(--orange);
  padding: 28px;
  text-transform: uppercase;
  letter-spacing: 0.04em;
  font-size: 0.92rem;
}

/* ------------------------------------------------------------------ */
/* Agenda : le programme groupe jour par jour                           */
/* ------------------------------------------------------------------ */
.agenda { display: flex; flex-direction: column; gap: clamp(36px, 5vw, 60px); }
.day-group[hidden] { display: none; }
.day-head {
  display: flex;
  align-items: baseline;
  flex-wrap: wrap;
  gap: 14px;
  padding-bottom: 14px;
  margin-bottom: 24px;
  border-bottom: 2px solid var(--orange);
}
.day-head-name { font-family: var(--mono); font-weight: 700; text-transform: uppercase; font-size: clamp(1.15rem, 2.6vw, 1.7rem); letter-spacing: 0.01em; margin: 0; }
.day-head-temps { text-transform: uppercase; font-size: 0.7rem; letter-spacing: 0.08em; font-weight: 700; color: var(--blue); background: var(--orange-soft); padding: 4px 10px; }
.day-head-count { margin-left: auto; font-size: 0.78rem; font-weight: 700; opacity: 0.85; }

/* ------------------------------------------------------------------ */
/* Grille de cartes                                                     */
/* ------------------------------------------------------------------ */
.card-grid {
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(300px, 1fr));
  gap: clamp(16px, 1.6vw, 22px);
}
/* Cartes : panneaux bleus bordes, texte blanc, accent orange (bichromie). */
.card {
  position: relative;
  display: flex;
  flex-direction: column;
  text-decoration: none;
  background: rgba(255, 255, 255, 0.05);
  color: var(--white);
  border: 2px solid rgba(255, 255, 255, 0.22);
  min-height: 100%;
  overflow: hidden;
  transition: transform 0.22s var(--ease-out), background 0.22s ease, border-color 0.22s ease;
}
.card:hover, .card:focus-visible {
  transform: translateY(-6px);
  background: rgba(255, 255, 255, 0.1);
  border-color: var(--orange);
}
/* Visuel portrait (4:5, format Instagram). aspect-ratio reserve l'espace, pas de saut de mise en page. */
.card-media {
  position: relative;
  display: block;
  aspect-ratio: 4 / 5;
  overflow: hidden;
  background: var(--blue);
}
.card-media img { width: 100%; height: 100%; object-fit: cover; display: block; transition: transform 0.5s var(--ease-out); }
.card:hover .card-media img, .card:focus-visible .card-media img { transform: scale(1.06); }
/* Categorie en pastille orange, posee en bas du visuel. */
.card-cat {
  position: absolute;
  left: 12px;
  bottom: 12px;
  background: var(--orange);
  color: var(--white);
  text-transform: uppercase;
  font-size: 0.66rem;
  letter-spacing: 0.06em;
  font-weight: 700;
  padding: 5px 10px;
}
.card-body { display: flex; flex-direction: column; gap: 10px; padding: 20px; flex-grow: 1; }
.card-top { display: flex; align-items: center; justify-content: space-between; gap: 10px; }
.card-time { display: inline-flex; align-items: center; gap: 7px; font-size: 0.82rem; font-weight: 700; color: var(--orange-soft); }
.card-parcours { text-transform: uppercase; font-size: 0.64rem; letter-spacing: 0.06em; font-weight: 700; opacity: 0.78; text-align: right; }
.ic { flex: none; }
.card-title {
  font-size: 1.08rem; line-height: 1.22; margin: 0; text-transform: uppercase; letter-spacing: 0.005em;
  display: -webkit-box; -webkit-line-clamp: 3; -webkit-box-orient: vertical; overflow: hidden;
}
.card-hook {
  font-size: 0.88rem; line-height: 1.5; margin: 0; flex-grow: 1; opacity: 0.92;
  display: -webkit-box; -webkit-line-clamp: 2; -webkit-box-orient: vertical; overflow: hidden;
}
.card-foot {
  display: flex; align-items: center; justify-content: space-between; gap: 10px;
  margin-top: 4px; padding-top: 12px; border-top: 1px solid rgba(255, 255, 255, 0.18);
}
.card-place { display: inline-flex; align-items: center; gap: 7px; font-size: 0.78rem; font-weight: 700; min-width: 0; }
.card-place > span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.card-arrow { flex: none; font-size: 1.25rem; line-height: 1; color: var(--orange-soft); transition: transform 0.25s var(--ease-out); }
.card:hover .card-arrow, .card:focus-visible .card-arrow { transform: translateX(5px); color: var(--orange); }

/* ------------------------------------------------------------------ */
/* Infos pratiques                                                      */
/* ------------------------------------------------------------------ */
.infos-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(250px, 1fr)); gap: 16px; }
.info-block { background: rgba(255, 255, 255, 0.05); border: 2px solid rgba(255, 255, 255, 0.28); padding: 26px; }
.info-block h3 { text-transform: uppercase; font-size: 0.86rem; letter-spacing: 0.05em; margin: 0 0 10px; color: var(--orange-soft); }
.info-block p { margin: 0; font-size: 0.92rem; }

/* ------------------------------------------------------------------ */
/* Page evenement                                                       */
/* ------------------------------------------------------------------ */
.event-hero { position: relative; background: var(--blue); color: var(--white); overflow: hidden; padding: clamp(40px, 7vw, 84px) 0 clamp(36px, 6vw, 68px); }
.event-hero > .wrap { position: relative; z-index: 1; }
.event-hero-grid { display: grid; grid-template-columns: minmax(0, 1fr) clamp(280px, 36%, 420px); gap: clamp(28px, 5vw, 56px); align-items: center; }
.event-hero-text { min-width: 0; }
/* Visuel portrait (4:5, format Instagram) de la fiche evenement. */
.event-hero-media { margin: 0; aspect-ratio: 4 / 5; overflow: hidden; border: 2px solid var(--white); background: rgba(255, 255, 255, 0.08); }
.event-hero-media img { width: 100%; height: 100%; object-fit: cover; display: block; }
.crumb { text-transform: uppercase; font-size: 0.72rem; letter-spacing: 0.06em; margin: 0 0 22px; }
.crumb a { color: var(--white); text-decoration: none; border-bottom: 1px solid var(--orange); }
.event-tags { display: flex; flex-wrap: wrap; gap: 10px; margin-bottom: 18px; }
.event-title { font-family: var(--mono); font-weight: 700; text-transform: uppercase; font-size: clamp(1.8rem, 4.6vw, 3.1rem); line-height: 1.08; margin: 0 0 18px; letter-spacing: 0.01em; }
.event-hook { font-size: clamp(1rem, 2.2vw, 1.25rem); max-width: 56ch; margin: 0 0 26px; }
.event-quick { list-style: none; display: flex; flex-wrap: wrap; gap: 12px 26px; padding: 0; margin: 0; }
.event-quick li { text-transform: uppercase; font-size: 0.8rem; letter-spacing: 0.04em; font-weight: 700; border-left: 3px solid var(--orange); padding-left: 12px; }

.event-layout { display: grid; grid-template-columns: minmax(0, 1fr) 340px; gap: clamp(32px, 5vw, 64px); align-items: start; }
.event-main { min-width: 0; }
.event-block { margin-bottom: 44px; }
.event-block h2 { text-transform: uppercase; font-size: 1.15rem; letter-spacing: 0.03em; margin: 0 0 18px; padding-bottom: 12px; border-bottom: 2px solid var(--orange); }
.event-block p { margin: 0 0 16px; max-width: 70ch; }
.discover-list { list-style: none; padding: 0; margin: 0; display: grid; gap: 12px; }
.discover-list li { position: relative; padding-left: 30px; max-width: 68ch; }
.discover-list li::before { content: "!"; position: absolute; left: 0; top: 0; font-weight: 700; color: var(--orange-soft); }
.audience { background: rgba(255, 255, 255, 0.05); border-left: 4px solid var(--orange); padding: 24px; }
.audience h2 { border-color: var(--orange); }
.audience p { margin: 0; }

/* Fiche pratique laterale */
.event-aside { position: sticky; top: 96px; }
.fiche { border: 2px solid rgba(255, 255, 255, 0.3); padding: 26px; background: rgba(255, 255, 255, 0.05); }
.fiche-title { text-transform: uppercase; font-size: 0.8rem; letter-spacing: 0.08em; font-weight: 700; color: var(--orange-soft); margin: 0 0 18px; }
.fiche-facts { margin: 0 0 22px; }
.fact { padding: 12px 0; border-top: 1.5px solid rgba(255, 255, 255, 0.2); }
.fact:first-child { border-top: 0; padding-top: 0; }
.fact dt { text-transform: uppercase; font-size: 0.68rem; letter-spacing: 0.07em; opacity: 0.75; }
.fact dd { margin: 5px 0 0; font-weight: 700; font-size: 0.92rem; }
.fiche-cta { width: 100%; text-align: center; }

/* Navigation precedent / suivant */
.event-nav { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; margin-top: 12px; }
.event-nav-link { display: flex; flex-direction: column; gap: 6px; text-decoration: none; border: 2px solid rgba(255, 255, 255, 0.3); padding: 18px; color: var(--white); transition: background 0.2s ease, border-color 0.2s ease; min-height: 44px; }
.event-nav-link.next { text-align: right; }
.event-nav-link:hover { background: rgba(255, 255, 255, 0.08); border-color: var(--orange); }
.event-nav-link.disabled { border-color: rgba(255, 255, 255, 0.12); pointer-events: none; }
.event-nav-dir { text-transform: uppercase; font-size: 0.7rem; letter-spacing: 0.08em; font-weight: 700; color: var(--orange-soft); }
.event-nav-title { font-size: 0.92rem; line-height: 1.25; }

/* ------------------------------------------------------------------ */
/* Pied de page                                                         */
/* ------------------------------------------------------------------ */
.site-footer { position: relative; background: var(--blue); color: var(--white); overflow: hidden; padding: clamp(56px, 8vw, 96px) 0 40px; }
.site-footer > .wrap { position: relative; z-index: 1; }
.footer-grid { display: grid; grid-template-columns: 1.4fr 1fr 1fr; gap: clamp(28px, 5vw, 56px); }
/* Bloc ACCRO du footer : logo + phrase + lien. */
.footer-accro { height: clamp(34px, 6vw, 48px); width: auto; display: block; }
.footer-base { font-size: 0.92rem; line-height: 1.55; margin: 18px 0 12px; max-width: 32ch; }
.footer-link { display: inline-block; text-decoration: none; text-transform: uppercase; font-size: 0.8rem; letter-spacing: 0.05em; font-weight: 700; color: var(--orange-soft); border-bottom: 2px solid var(--orange); padding-bottom: 2px; transition: color 0.2s ease; }
.footer-link:hover, .footer-link:focus-visible { color: var(--white); }
.footer-meta { font-weight: 700; }
.footer-title { text-transform: uppercase; font-size: 0.78rem; letter-spacing: 0.08em; color: var(--orange-soft); font-weight: 700; margin: 0 0 12px; }
.footer-col p { font-size: 0.9rem; margin: 0 0 12px; max-width: 36ch; }
.footer-nav { display: flex; flex-direction: column; gap: 8px; }
.footer-nav a { text-decoration: none; text-transform: uppercase; font-size: 0.78rem; letter-spacing: 0.05em; border-bottom: 1px solid var(--orange); width: fit-content; padding-bottom: 2px; }
/* Bandeau partenaires institutionnels : panneau blanc (logos en couleurs
   officielles), pose sobrement au-dessus de la mention legale. */
/* Bandeau partenaires : image transparente fournie, posee directement (sans panneau). */
.footer-partners {
  background: transparent;
  margin-top: clamp(40px, 6vw, 64px);
  display: flex;
  justify-content: center;
}
.footer-partners img { width: 100%; max-width: 820px; height: auto; display: block; }
.footer-bottom { margin-top: clamp(24px, 4vw, 36px); padding-top: 22px; border-top: 1px solid rgba(255, 255, 255, 0.25); }
.footer-bottom p { font-size: 0.76rem; text-transform: uppercase; letter-spacing: 0.05em; margin: 0; opacity: 0.8; }

/* Tout le site est sur fond bleu : anneau de focus orange clair (4.98:1 sur --blue) */
:focus-visible { outline: 3px solid var(--orange-soft); outline-offset: 3px; }
/* Menu mobile (nav sur fond bleu) : anneau de focus orange clair */
@media (max-width: 720px) { .nav a:focus-visible { outline-color: var(--orange-soft); } }

/* ------------------------------------------------------------------ */
/* Responsive                                                           */
/* ------------------------------------------------------------------ */
@media (max-width: 920px) {
  .event-layout { grid-template-columns: 1fr; }
  .event-hero-grid { grid-template-columns: 1fr; }
  .event-hero-media { order: -1; max-width: 420px; }
  .event-aside { position: static; }
  .footer-grid { grid-template-columns: 1fr 1fr; }
  .footer-brand { grid-column: 1 / -1; }
  .refine { grid-template-columns: 1fr 1fr; }
  .refine .btn-reset { grid-column: 1 / -1; }
  .hero-temps { grid-template-columns: 1fr; }
}

@media (max-width: 720px) {
  .nav-toggle { display: inline-flex; }
  .nav {
    position: fixed;
    inset: 76px 0 auto 0;
    flex-direction: column;
    align-items: stretch;
    gap: 0;
    background: var(--blue);
    padding: 8px var(--gutter) 24px;
    transform: translateY(-120%);
    transition: transform 0.25s ease;
    border-bottom: 2px solid var(--orange);
  }
  body.nav-open .nav { transform: translateY(0); }
  .nav a { color: var(--white); padding: 16px 0; border-bottom: 1px solid rgba(255, 255, 255, 0.2); }
  .nav a:hover { border-color: var(--orange); }
  .nav-cta { text-align: center; margin-top: 12px; }
  body.nav-open .nav-toggle span:nth-child(1) { transform: translateY(7px) rotate(45deg); }
  body.nav-open .nav-toggle span:nth-child(2) { opacity: 0; }
  body.nav-open .nav-toggle span:nth-child(3) { transform: translateY(-7px) rotate(-45deg); }
  .hero-temps { grid-template-columns: 1fr; }
  /* Header de hauteur stable sur mobile : le menu fixe reste aligne. */
  .site-header.scrolled .header-inner { min-height: 76px; }
  .site-header.scrolled .logo-base { opacity: 0.85; max-height: none; }
  .header-inner { gap: 10px; }
  .refine { grid-template-columns: 1fr; }
  /* Onglets temps forts : empiles en pleine largeur sur mobile. */
  .temps-tabs { flex-direction: column; }
  .temps-tab { border-right: 0; border-bottom: 2px solid rgba(255, 255, 255, 0.4); justify-content: space-between; }
  .temps-tab:last-child { border-bottom: 0; }
  .event-nav { grid-template-columns: 1fr; }
  .event-nav-link.next { text-align: left; }
  .footer-grid { grid-template-columns: 1fr; }
}
"""


# ---------------------------------------------------------------------------
# Verification finale
# ---------------------------------------------------------------------------

def verify(events, written_files):
    print("\nVerification :")
    ok = True

    # 1. Aucun tiret cadratin ni demi-cadratin dans les fichiers generes.
    dash_re = re.compile("[" + _DASH_CHARS + "]")
    dash_hits = []
    for path in written_files:
        with open(path, encoding="utf-8") as fh:
            for ln, line in enumerate(fh, 1):
                if dash_re.search(line):
                    dash_hits.append((path, ln))
    if dash_hits:
        ok = False
        print("  [ECHEC] Tirets cadratin detectes :")
        for p, ln in dash_hits[:20]:
            print("    " + os.path.relpath(p, ROOT) + ":" + str(ln))
    else:
        print("  [OK] Aucun tiret cadratin ni demi-cadratin (" + str(len(written_files)) + " fichiers).")

    # 2. Le CSS est reference dans chaque page HTML du site (hors newsletter,
    #    qui est un HTML e-mail autonome a styles en ligne).
    css_missing = []
    for path in written_files:
        if not path.endswith(".html"):
            continue
        if (os.sep + "newsletter" + os.sep) in path:
            continue
        with open(path, encoding="utf-8") as fh:
            if "assets/style.css" not in fh.read():
                css_missing.append(path)
    if css_missing:
        ok = False
        print("  [ECHEC] CSS non reference dans :")
        for p in css_missing:
            print("    " + os.path.relpath(p, ROOT))
    else:
        print("  [OK] assets/style.css reference dans toutes les pages.")

    # 3. Les liens des cartes (index) resolvent vers un fichier existant.
    broken = []
    for ev in events:
        target = os.path.join(PROG_DIR, page_name(ev))
        if not os.path.exists(target):
            broken.append(page_name(ev))
    if broken:
        ok = False
        print("  [ECHEC] Liens de cartes casses : " + ", ".join(broken))
    else:
        print("  [OK] Les " + str(len(events)) + " liens de cartes resolvent.")

    # 3b. Chaque visuel portrait (raster fourni ou placeholder SVG) existe.
    img_broken = []
    for ev in events:
        target = os.path.join(_events_dir(), event_image_file(ev))
        if not os.path.exists(target):
            img_broken.append(event_image_file(ev))
    if img_broken:
        ok = False
        print("  [ECHEC] Visuels portrait manquants : " + ", ".join(img_broken))
    else:
        print("  [OK] Les " + str(len(events)) + " visuels portrait (4:5) resolvent.")

    # 4. Les liens precedent / suivant resolvent.
    nav_broken = []
    n = len(events)
    for i, ev in enumerate(events):
        for j in (i - 1, i + 1):
            if 0 <= j < n:
                target = os.path.join(PROG_DIR, page_name(events[j]))
                if not os.path.exists(target):
                    nav_broken.append(page_name(events[j]))
    if nav_broken:
        ok = False
        print("  [ECHEC] Liens precedent/suivant casses : " + ", ".join(set(nav_broken)))
    else:
        print("  [OK] Tous les liens precedent/suivant resolvent.")

    # 5. Slugs uniques.
    names = [page_name(ev) for ev in events]
    dupes = set(x for x in names if names.count(x) > 1)
    if dupes:
        ok = False
        print("  [ECHEC] Slugs en double : " + ", ".join(dupes))
    else:
        print("  [OK] Slugs uniques (" + str(len(names)) + ").")

    return ok


# ---------------------------------------------------------------------------
# Newsletter complete (HTML compatible e-mail, importable dans Mailchimp)
# ---------------------------------------------------------------------------

# URL publique vers laquelle pointent les liens de la newsletter. Si BASE_URL
# est vide, on retombe sur le site d'ACCRO (a remplacer par l'URL du site REC!).
NEWS_URL = BASE_URL.rstrip("/") if BASE_URL else "https://accro-grandest.fr"
_M = "'Courier New',Courier,monospace"  # police monospace web-safe (e-mail)


def _news_event(ev):
    """Une ligne evenement dans la newsletter (horaire, titre, lieu, format)."""
    title = esc(ev["Titre optimisé"])
    if BASE_URL:
        title = ('<a href="' + NEWS_URL + '/programme/' + event_slug(ev)
                 + '.html" target="_blank" style="color:#ffffff;text-decoration:none;">'
                 + title + '</a>')
    meta = " &middot; ".join(x for x in [esc(ev["Lieu"]), esc(ev["Catégorie"])] if x)
    return (
        '<div style="padding:11px 0;border-top:1px solid rgba(255,255,255,0.18);">'
        '<div style="font-family:' + _M + ';font-size:12px;font-weight:bold;'
        'color:#FFC2A0;letter-spacing:1px;">' + esc(ev["Horaire"]) + '</div>'
        '<div style="font-family:' + _M + ';font-size:15px;font-weight:bold;'
        'color:#ffffff;line-height:1.35;padding-top:2px;">' + title + '</div>'
        '<div style="font-family:' + _M + ';font-size:12px;color:#cfc6ff;'
        'padding-top:3px;">' + meta + '</div>'
        '</div>')


def render_newsletter(events):
    """Genere la newsletter complete (tout le programme), prete pour Mailchimp."""
    # Libelle de jour le plus court par numero de jour.
    day_labels = {}
    for ev in events:
        d = day_number(ev["Jour"])
        lbl = ev["Jour"]
        if d not in day_labels or len(lbl) < len(day_labels[d]):
            day_labels[d] = lbl

    # Sections par temps fort, puis par jour.
    sections = ""
    for t in TEMPS_FORTS:
        evs = [e for e in events if temps_for(e) == t["key"]]
        groups = []
        for e in evs:
            d = day_number(e["Jour"])
            if not groups or groups[-1][0] != d:
                groups.append((d, [e]))
            else:
                groups[-1][1].append(e)
        days_html = ""
        for d, dl in groups:
            days_html += (
                '<div style="font-family:' + _M + ';font-size:13px;font-weight:bold;'
                'text-transform:uppercase;letter-spacing:1px;color:#ffffff;'
                'padding:20px 0 4px 0;">' + esc(day_labels[d]) + '</div>'
                + "".join(_news_event(e) for e in dl))
        sections += (
            '<tr><td style="padding:0 32px;">'
            '<div style="background-color:#FF5C00;padding:13px 18px;margin-top:32px;">'
            '<div style="font-family:' + _M + ';font-size:13px;font-weight:bold;'
            'color:#ffffff;letter-spacing:1px;">' + esc(t["num"]) + ' &middot; '
            + esc(t["dates"]) + '</div>'
            '<div style="font-family:' + _M + ';font-size:22px;font-weight:bold;'
            'text-transform:uppercase;color:#ffffff;line-height:1.1;padding-top:2px;">'
            + esc(t["name"]) + '</div></div>'
            '<p style="font-family:' + _M + ';font-size:13px;line-height:1.6;'
            'color:#ffffff;margin:12px 0 0 0;">' + esc(t["desc"]) + '</p>'
            + days_html + '</td></tr>')

    head_block = (
        '<tr><td style="padding:28px 32px 18px 32px;" align="left">'
        '<div style="font-family:' + _M + ';font-size:13px;letter-spacing:2px;'
        'text-transform:uppercase;color:#FFC2A0;font-weight:bold;">ACCRO présente</div>'
        '<div style="font-family:Arial,Helvetica,sans-serif;font-size:64px;line-height:1;'
        'font-weight:bold;color:#ffffff;letter-spacing:-1px;padding-top:10px;">'
        'REC<span style="color:#FF5C00;">!</span></div>'
        '<div style="font-family:Arial,Helvetica,sans-serif;font-size:18px;line-height:1.3;'
        'font-weight:bold;color:#ffffff;padding-top:10px;">Rencontres Européennes<br>'
        'de l\'Économie Créative</div></td></tr>'
        '<tr><td style="padding:0 32px;"><table role="presentation" width="100%" '
        'cellpadding="0" cellspacing="0" border="0"><tr><td style="background-color:#FF5C00;'
        'padding:12px 18px;font-family:' + _M + ';font-size:15px;font-weight:bold;'
        'letter-spacing:1px;text-transform:uppercase;color:#ffffff;" align="center">'
        '8 au 14 juin 2026 &middot; Strasbourg</td></tr></table></td></tr>'
        '<tr><td style="padding:26px 32px 8px 32px;" align="left">'
        '<div style="font-family:' + _M + ';font-size:20px;line-height:1.5;color:#ffffff;'
        'font-weight:bold;">' + esc(EVENT_PUNCHLINE) + '</div>'
        '<p style="margin:16px 0 0 0;font-family:' + _M + ';font-size:15px;line-height:1.7;'
        'color:#ffffff;">Du 8 au 14 juin 2026, REC! réunit à Strasbourg les '
        'professionnels, les étudiants et le grand public autour des industries '
        'culturelles et créatives. Voici le programme complet, jour par jour.</p>'
        '</td></tr>')

    cta = (
        '<tr><td style="padding:24px 32px 4px 32px;" align="center">'
        '<table role="presentation" cellpadding="0" cellspacing="0" border="0">'
        '<tr><td bgcolor="#FF5C00"><a href="' + NEWS_URL + '" target="_blank" '
        'style="display:inline-block;padding:15px 30px;font-family:' + _M + ';'
        'font-size:14px;font-weight:bold;letter-spacing:1px;text-transform:uppercase;'
        'color:#ffffff;text-decoration:none;">Voir le programme sur le site</a>'
        '</td></tr></table></td></tr>')

    infos = (
        '<tr><td style="padding:30px 32px 0 32px;" align="left">'
        '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" '
        'border="0" style="background-color:#2b0fb0;"><tr><td style="padding:18px 20px;">'
        '<div style="font-family:' + _M + ';font-size:13px;letter-spacing:2px;'
        'text-transform:uppercase;color:#FFC2A0;font-weight:bold;">Infos pratiques</div>'
        '<p style="margin:10px 0 0 0;font-family:' + _M + ';font-size:14px;line-height:1.7;'
        'color:#ffffff;"><strong>Dates et lieu :</strong> du 8 au 14 juin 2026, '
        'Strasbourg.<br><strong>Accès :</strong> la plupart des rendez-vous sont '
        'gratuits ; certains formats demandent une inscription préalable.</p>'
        '</td></tr></table></td></tr>')

    footer = (
        '<tr><td style="padding:30px 32px 28px 32px;border-top:1px solid '
        'rgba(255,255,255,0.25);" align="left">'
        '<p style="margin:0;font-family:' + _M + ';font-size:13px;line-height:1.7;'
        'color:#ffffff;">Organisée par ACCRO, cluster des industries culturelles et '
        'créatives du Grand Est. Avec le soutien de l\'Eurométropole de Strasbourg.</p>'
        '<p style="margin:12px 0 0 0;font-family:' + _M + ';font-size:13px;line-height:1.7;'
        'color:#ffffff;">Projet soutenu par le Contrat triennal Strasbourg capitale '
        'européenne 2024-2026.</p>'
        '<p style="margin:16px 0 0 0;font-family:' + _M + ';font-size:13px;">'
        '<a href="' + NEWS_URL + '" target="_blank" style="color:#FFC2A0;font-weight:bold;'
        'text-decoration:none;border-bottom:1px solid #FF5C00;">accro-grandest.fr</a></p>'
        '<p style="margin:22px 0 0 0;font-family:Arial,Helvetica,sans-serif;font-size:11px;'
        'line-height:1.6;color:#cfc6ff;">Vous recevez cet e-mail car vous êtes abonné aux '
        'actualités d\'ACCRO.<br>*|LIST:COMPANY|* &middot; *|HTML:LIST_ADDRESS_HTML|*<br>'
        '<a href="*|UNSUB|*" style="color:#cfc6ff;text-decoration:underline;">Se '
        'désabonner</a> &middot; <a href="*|UPDATE_PROFILE|*" style="color:#cfc6ff;'
        'text-decoration:underline;">Mettre à jour mes préférences</a></p></td></tr>')

    pre = ("Le programme complet de REC! 2026, du 8 au 14 juin à Strasbourg : "
           + str(len(events)) + " rendez-vous, 3 temps forts.")

    return (
        '<!DOCTYPE html>\n<html lang="fr" xmlns="http://www.w3.org/1999/xhtml">\n<head>\n'
        '<meta charset="utf-8">\n'
        '<meta name="viewport" content="width=device-width, initial-scale=1">\n'
        '<meta http-equiv="X-UA-Compatible" content="IE=edge">\n'
        '<title>REC! 2026, programme complet</title>\n'
        '<!--[if mso]><style type="text/css">body,table,td,a{font-family:Courier New,'
        'Courier,monospace !important;}</style><![endif]-->\n</head>\n'
        '<body style="margin:0;padding:0;background-color:#2b0fb0;">\n'
        '<div style="display:none;max-height:0;overflow:hidden;mso-hide:all;font-size:1px;'
        'line-height:1px;color:#2b0fb0;">' + esc(pre) + '</div>\n'
        '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" '
        'style="background-color:#2b0fb0;"><tr><td align="center" style="padding:24px 12px;">'
        '<table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" '
        'style="width:600px;max-width:600px;background-color:#3F12FC;">'
        + head_block + cta + sections
        + '<tr><td style="padding:8px 32px 0 32px;"></td></tr>'
        + infos + cta + footer
        + '</table></td></tr></table>\n</body>\n</html>\n')


def _news_footer():
    """Pied de page commun des newsletters (mentions + balises Mailchimp)."""
    return (
        '<tr><td style="padding:30px 32px 28px 32px;border-top:1px solid '
        'rgba(255,255,255,0.25);" align="left">'
        '<p style="margin:0;font-family:' + _M + ';font-size:13px;line-height:1.7;'
        'color:#ffffff;">Organisée par ACCRO, cluster des industries culturelles et '
        'créatives du Grand Est. Avec le soutien de l\'Eurométropole de Strasbourg.</p>'
        '<p style="margin:12px 0 0 0;font-family:' + _M + ';font-size:13px;line-height:1.7;'
        'color:#ffffff;">Projet soutenu par le Contrat triennal Strasbourg capitale '
        'européenne 2024-2026.</p>'
        '<p style="margin:16px 0 0 0;font-family:' + _M + ';font-size:13px;">'
        '<a href="' + NEWS_URL + '" target="_blank" style="color:#FFC2A0;font-weight:bold;'
        'text-decoration:none;border-bottom:1px solid #FF5C00;">accro-grandest.fr</a></p>'
        '<p style="margin:22px 0 0 0;font-family:Arial,Helvetica,sans-serif;font-size:11px;'
        'line-height:1.6;color:#cfc6ff;">Vous recevez cet e-mail car vous êtes abonné aux '
        'actualités d\'ACCRO.<br>*|LIST:COMPANY|* &middot; *|HTML:LIST_ADDRESS_HTML|*<br>'
        '<a href="*|UNSUB|*" style="color:#cfc6ff;text-decoration:underline;">Se '
        'désabonner</a> &middot; <a href="*|UPDATE_PROFILE|*" style="color:#cfc6ff;'
        'text-decoration:underline;">Mettre à jour mes préférences</a></p></td></tr>')


def _news_cta(label):
    """Bouton CTA orange (table bulletproof) vers le site."""
    return (
        '<tr><td style="padding:24px 32px 4px 32px;" align="center">'
        '<table role="presentation" cellpadding="0" cellspacing="0" border="0">'
        '<tr><td bgcolor="#FF5C00"><a href="' + NEWS_URL + '" target="_blank" '
        'style="display:inline-block;padding:16px 32px;font-family:' + _M + ';'
        'font-size:14px;font-weight:bold;letter-spacing:1px;text-transform:uppercase;'
        'color:#ffffff;text-decoration:none;">' + esc(label) + '</a></td></tr>'
        '</table></td></tr>')


def render_newsletter_invite(events):
    """Newsletter d'invitation : rappel de REC!, apercu du programme, appel a s'inscrire."""
    temps_counts = {t["key"]: sum(1 for e in events if temps_for(e) == t["key"])
                    for t in TEMPS_FORTS}

    head_block = (
        '<tr><td style="padding:28px 32px 18px 32px;" align="left">'
        '<div style="font-family:' + _M + ';font-size:13px;letter-spacing:2px;'
        'text-transform:uppercase;color:#FFC2A0;font-weight:bold;">ACCRO présente</div>'
        '<div style="font-family:Arial,Helvetica,sans-serif;font-size:64px;line-height:1;'
        'font-weight:bold;color:#ffffff;letter-spacing:-1px;padding-top:10px;">'
        'REC<span style="color:#FF5C00;">!</span></div>'
        '<div style="font-family:Arial,Helvetica,sans-serif;font-size:18px;line-height:1.3;'
        'font-weight:bold;color:#ffffff;padding-top:10px;">Rencontres Européennes<br>'
        'de l\'Économie Créative</div></td></tr>'
        '<tr><td style="padding:0 32px;"><table role="presentation" width="100%" '
        'cellpadding="0" cellspacing="0" border="0"><tr><td style="background-color:#FF5C00;'
        'padding:12px 18px;font-family:' + _M + ';font-size:15px;font-weight:bold;'
        'letter-spacing:1px;text-transform:uppercase;color:#ffffff;" align="center">'
        '8 au 14 juin 2026 &middot; Strasbourg</td></tr></table></td></tr>')

    # Rappel : c'est quoi REC! (presentation officielle).
    pres_paras = "".join(
        '<p style="margin:14px 0 0 0;font-family:' + _M + ';font-size:14px;line-height:1.7;'
        'color:#ffffff;">' + esc(par) + '</p>' for par in PRES_PARAS)
    intro = (
        '<tr><td style="padding:26px 32px 8px 32px;" align="left">'
        '<div style="font-family:' + _M + ';font-size:20px;line-height:1.5;color:#ffffff;'
        'font-weight:bold;">' + esc(EVENT_PUNCHLINE) + '</div>'
        '<div style="font-family:' + _M + ';font-size:13px;letter-spacing:2px;'
        'text-transform:uppercase;color:#FFC2A0;font-weight:bold;padding-top:22px;">'
        'C\'est quoi REC!</div>'
        '<p style="margin:8px 0 0 0;font-family:' + _M + ';font-size:15px;line-height:1.6;'
        'color:#ffffff;font-weight:bold;">' + esc(PRES_HEADING) + '</p>'
        + pres_paras + '</td></tr>')

    # Apercu du programme : 3 temps forts avec quelques rendez-vous phares.
    blocks = (
        '<tr><td style="padding:30px 32px 0 32px;">'
        '<div style="font-family:' + _M + ';font-size:13px;letter-spacing:2px;'
        'text-transform:uppercase;color:#FFC2A0;font-weight:bold;">Au programme &middot; '
        + str(len(events)) + ' rendez-vous</div></td></tr>')
    for t in TEMPS_FORTS:
        evs = [e for e in events if temps_for(e) == t["key"]]
        samples = "".join(
            '<div style="font-family:' + _M + ';font-size:14px;line-height:1.4;'
            'color:#ffffff;padding:6px 0 6px 16px;border-left:3px solid #FF5C00;'
            'margin-top:8px;">' + esc(e["Titre optimisé"]) + '</div>'
            for e in evs[:3])
        more = max(0, temps_counts[t["key"]] - 3)
        more_html = ('<div style="font-family:' + _M + ';font-size:13px;color:#FFC2A0;'
                     'font-weight:bold;padding-top:10px;">+ ' + str(more)
                     + ' autres rendez-vous</div>') if more else ""
        blocks += (
            '<tr><td style="padding:0 32px;">'
            '<div style="background-color:#FF5C00;padding:13px 18px;margin-top:24px;">'
            '<div style="font-family:' + _M + ';font-size:13px;font-weight:bold;'
            'color:#ffffff;letter-spacing:1px;">' + esc(t["num"]) + ' &middot; '
            + esc(t["dates"]) + '</div>'
            '<div style="font-family:' + _M + ';font-size:22px;font-weight:bold;'
            'text-transform:uppercase;color:#ffffff;line-height:1.1;padding-top:2px;">'
            + esc(t["name"]) + '</div></div>'
            '<p style="font-family:' + _M + ';font-size:13px;line-height:1.6;color:#ffffff;'
            'margin:12px 0 0 0;">' + esc(t["public"]) + '. ' + esc(t["desc"]) + '.</p>'
            + samples + more_html + '</td></tr>')

    # Incitation a l'inscription.
    inscription = (
        '<tr><td style="padding:30px 32px 0 32px;" align="left">'
        '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" '
        'style="background-color:#2b0fb0;"><tr><td style="padding:18px 20px;">'
        '<div style="font-family:' + _M + ';font-size:13px;letter-spacing:2px;'
        'text-transform:uppercase;color:#FFC2A0;font-weight:bold;">Réservez votre place</div>'
        '<p style="margin:10px 0 0 0;font-family:' + _M + ';font-size:14px;line-height:1.7;'
        'color:#ffffff;">La plupart des rendez-vous sont gratuits. Certains formats '
        'demandent une inscription préalable : découvrez le programme complet et '
        'inscrivez-vous dès maintenant sur le site.</p>'
        '</td></tr></table></td></tr>')

    pre = ("REC! 2026, du 8 au 14 juin a Strasbourg : decouvrez le programme et "
           "inscrivez-vous.")

    return (
        '<!DOCTYPE html>\n<html lang="fr" xmlns="http://www.w3.org/1999/xhtml">\n<head>\n'
        '<meta charset="utf-8">\n'
        '<meta name="viewport" content="width=device-width, initial-scale=1">\n'
        '<meta http-equiv="X-UA-Compatible" content="IE=edge">\n'
        '<title>REC! 2026, inscrivez-vous</title>\n'
        '<!--[if mso]><style type="text/css">body,table,td,a{font-family:Courier New,'
        'Courier,monospace !important;}</style><![endif]-->\n</head>\n'
        '<body style="margin:0;padding:0;background-color:#2b0fb0;">\n'
        '<div style="display:none;max-height:0;overflow:hidden;mso-hide:all;font-size:1px;'
        'line-height:1px;color:#2b0fb0;">' + esc(pre) + '</div>\n'
        '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" '
        'style="background-color:#2b0fb0;"><tr><td align="center" style="padding:24px 12px;">'
        '<table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" '
        'style="width:600px;max-width:600px;background-color:#3F12FC;">'
        + head_block + intro + _news_cta("Je m'inscris")
        + blocks
        + inscription + _news_cta("Voir le programme et s'inscrire")
        + _news_footer()
        + '</table></td></tr></table>\n</body>\n</html>\n')


# ---------------------------------------------------------------------------
# Manifeste des visuels a produire (pour le graphiste)
# ---------------------------------------------------------------------------

# Colonnes du tableau de production des visuels (contenu des visuels + intervenants).
MANIFEST_HEADERS = [
    "N°", "Jour", "Horaire", "Lieu", "Format", "Parcours thématique",
    "Titre", "Intervenant(s)", "Concept visuel", "Éléments graphiques",
    "Ambiance", "Prompt image (EN)",
    "Fichier attendu (portrait 1080x1350)", "Statut",
]


def _manifest_rows(events):
    """Construit les lignes du tableau (et compte les visuels deja fournis)."""
    rows = []
    done = 0
    for ev in events:
        slug = event_slug(ev)
        raster = find_raster(slug)
        if raster:
            done += 1
        rows.append([
            ev.get("N°", ""), ev["Jour"], ev["Horaire"], ev["Lieu"],
            ev["Catégorie"], ev["Parcours thématique"], ev["Titre optimisé"],
            ev.get("Intervenant(s)", ""), ev.get("Concept visuel", ""),
            ev.get("Éléments graphiques", ""), ev.get("Ambiance", ""),
            ev.get("Prompt image (EN)", ""),
            raster or (slug + ".jpg"),
            "FOURNI" if raster else "A PRODUIRE",
        ])
    return rows, done


def write_manifest(events):
    """Genere le tableau du contenu des visuels (avec intervenants), CSV + XLSX.

    Une ligne par evenement : infos pratiques, contenu du visuel (concept,
    elements graphiques, ambiance, prompt image), intervenant(s), nom de fichier
    attendu et statut (FOURNI / A PRODUIRE). Regenere a chaque build.
    """
    rows, done = _manifest_rows(events)

    # CSV (separateur point-virgule, UTF-8 BOM pour les accents dans Excel).
    csv_path = os.path.join(ROOT, "visuels_a_produire.csv")
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh, delimiter=";")
        writer.writerow(MANIFEST_HEADERS)
        writer.writerows(rows)

    # XLSX mis en forme (en-tete aux couleurs REC!, largeurs, retour a la ligne).
    xlsx_path = os.path.join(ROOT, "visuels_a_produire.xlsx")
    try:
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Visuels REC! 2026"
        head_fill = PatternFill("solid", fgColor="3F12FC")
        head_font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
        thin = Side(style="thin", color="D9D9D9")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        ws.append(MANIFEST_HEADERS)
        for c in ws[1]:
            c.fill = head_fill
            c.font = head_font
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            c.border = border
        for r in rows:
            ws.append(r)
        # Largeurs de colonnes (indexees sur MANIFEST_HEADERS).
        widths = [5, 16, 16, 24, 18, 22, 40, 24, 40, 40, 34, 52, 34, 12]
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
        wrap_cols = {7, 9, 10, 11, 12}  # titre, concept, elements, ambiance, prompt
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(
                    vertical="top",
                    wrap_text=(cell.column in wrap_cols))
                cell.border = border
                cell.font = Font(name="Arial", size=10)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        wb.save(xlsx_path)
    except Exception as exc:  # openpyxl indisponible : le CSV suffit
        xlsx_path = None
        print("  (XLSX non genere : " + str(exc) + ")")

    return csv_path, xlsx_path, done


# ---------------------------------------------------------------------------
# Programme principal
# ---------------------------------------------------------------------------

def main():
    print("Lecture des fiches web dans " + os.path.relpath(DATA_DIR, ROOT) + "/ ...")
    events = load_rows()
    events.sort(key=sort_key)
    print("  " + str(len(events)) + " evenements charges et tries.")

    os.makedirs(PROG_DIR, exist_ok=True)
    os.makedirs(ASSETS_DIR, exist_ok=True)

    written = []

    # Feuille de style.
    css_path = os.path.join(ASSETS_DIR, "style.css")
    with open(css_path, "w", encoding="utf-8") as fh:
        fh.write(render_css())
    written.append(css_path)

    # Page d'accueil.
    index_path = os.path.join(ROOT, "index.html")
    with open(index_path, "w", encoding="utf-8") as fh:
        fh.write(render_index(events))
    written.append(index_path)

    # Nettoyage des anciennes pages evenement pour repartir d'un etat propre.
    for old in glob.glob(os.path.join(PROG_DIR, "*.html")):
        os.remove(old)

    # Visuels portrait : on regenere les placeholders SVG (les vrais visuels
    # raster fournis par l'utilisateur ne sont jamais touches).
    events_dir = _events_dir()
    os.makedirs(events_dir, exist_ok=True)
    for old in glob.glob(os.path.join(events_dir, "*.svg")):
        os.remove(old)

    placeholders = 0
    rasters = 0
    for ev in events:
        slug = event_slug(ev)
        if find_raster(slug):
            rasters += 1
            continue
        svg_path = os.path.join(events_dir, slug + ".svg")
        with open(svg_path, "w", encoding="utf-8") as fh:
            fh.write(build_event_svg(ev))
        written.append(svg_path)
        placeholders += 1

    # Une page par evenement, avec navigation chronologique.
    n = len(events)
    for i, ev in enumerate(events):
        prev_ev = events[i - 1] if i > 0 else None
        next_ev = events[i + 1] if i < n - 1 else None
        path = os.path.join(PROG_DIR, page_name(ev))
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(render_event(ev, prev_ev, next_ev))
        written.append(path)

    # Tableau du contenu des visuels (+ intervenants), CSV et XLSX.
    manifest_csv, manifest_xlsx, done = write_manifest(events)

    # Newsletter complete (programme integral), prete pour Mailchimp.
    news_dir = os.path.join(ROOT, "newsletter")
    os.makedirs(news_dir, exist_ok=True)
    news_path = os.path.join(news_dir, "newsletter-rec-2026-programme.html")
    with open(news_path, "w", encoding="utf-8") as fh:
        fh.write(render_newsletter(events))
    written.append(news_path)

    invite_path = os.path.join(news_dir, "newsletter-rec-2026-invitation.html")
    with open(invite_path, "w", encoding="utf-8") as fh:
        fh.write(render_newsletter_invite(events))
    written.append(invite_path)

    print("  " + str(n) + " pages evenement generees dans programme/.")
    print("  index.html et assets/style.css generes.")
    print("  newsletter complete : newsletter/" + os.path.basename(news_path))
    print("\nVisuels portrait (4:5, 1080x1350) :")
    print("  fournis par le graphiste : " + str(rasters) + " / " + str(n))
    print("  placeholders en attente  : " + str(placeholders) + " / " + str(n))
    print("  tableau (contenu + intervenants) : "
          + os.path.basename(manifest_csv)
          + (" + " + os.path.basename(manifest_xlsx) if manifest_xlsx else ""))

    ok = verify(events, written)

    if ok:
        print("\nBuild termine avec succes. Ouvrez index.html pour previsualiser.")
    else:
        print("\nBuild termine AVEC DES ERREURS (voir ci-dessus).")
        sys.exit(1)


if __name__ == "__main__":
    main()
