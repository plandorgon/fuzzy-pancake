"""
Script de génération de la présentation PowerPoint :
"L'Huile d'Olive au Maroc - État des Lieux 2026"

Données sources :
  - Le Matin, L'Observateur, APA News, Agence Ecofin, Olive Oil Times,
    Morocco World News, Interprolive, Ministère de l'Agriculture du Maroc
"""

import io
import math
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.chart.data import ChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml
from lxml import etree
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import numpy as np
from PIL import Image, ImageDraw, ImageFont
import os

# ─────────────────────────────────────────────────────────────────────────────
# PALETTE
# ─────────────────────────────────────────────────────────────────────────────
OLIVE_DARK   = RGBColor(0x3D, 0x6B, 0x10)   # vert olive foncé
OLIVE_MID    = RGBColor(0x6A, 0x9A, 0x2A)   # vert olive moyen
OLIVE_LIGHT  = RGBColor(0xA8, 0xC8, 0x5A)   # vert clair
GOLD         = RGBColor(0xD4, 0xA0, 0x17)   # or
GOLD_LIGHT   = RGBColor(0xF5, 0xD0, 0x60)   # or clair
CREAM        = RGBColor(0xFD, 0xF8, 0xEC)   # crème
WHITE        = RGBColor(0xFF, 0xFF, 0xFF)
CHARCOAL     = RGBColor(0x22, 0x22, 0x22)
RED_ACCENT   = RGBColor(0xC0, 0x39, 0x2B)

# hex helpers
HEX_OLIVE_DARK  = "3D6B10"
HEX_OLIVE_MID   = "6A9A2A"
HEX_OLIVE_LIGHT = "A8C85A"
HEX_GOLD        = "D4A017"
HEX_GOLD_LIGHT  = "F5D060"
HEX_CREAM       = "FDF8EC"
HEX_RED         = "C0392B"


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def set_slide_bg(slide, color: RGBColor):
    """Solid background on slide."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def set_slide_bg_gradient(slide, color1_hex: str, color2_hex: str):
    """Gradient background via raw XML."""
    bg = slide.background
    fill = bg.fill
    fill.gradient()
    gs = fill.gradient_stops
    gs[0].position = 0.0
    gs[0].color.rgb = RGBColor.from_string(color1_hex)
    gs[1].position = 1.0
    gs[1].color.rgb = RGBColor.from_string(color2_hex)


def add_rect(slide, left, top, width, height, fill_color=None, line_color=None,
             line_width=None, transparency=0):
    from pptx.util import Pt as _Pt
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        left, top, width, height
    )
    shape.line.fill.background()
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
        if line_width:
            shape.line.width = line_width
    else:
        shape.line.fill.background()
    return shape


def add_text_box(slide, text, left, top, width, height,
                 font_size=18, bold=False, italic=False,
                 color=WHITE, align=PP_ALIGN.LEFT,
                 wrap=True, font_name="Calibri"):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = wrap
    tf.auto_size = None
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = font_name
    return txBox


def add_text_box_multiline(slide, lines, left, top, width, height,
                            default_size=18, default_bold=False,
                            default_color=WHITE, align=PP_ALIGN.LEFT,
                            font_name="Calibri"):
    """lines = list of dicts: {text, size, bold, color, italic, spacing_before}"""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, ln in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.alignment = ln.get("align", align)
        if "spacing_before" in ln:
            p.space_before = Pt(ln["spacing_before"])
        if "spacing_after" in ln:
            p.space_after = Pt(ln["spacing_after"])
        run = p.add_run()
        run.text = ln.get("text", "")
        run.font.size = Pt(ln.get("size", default_size))
        run.font.bold = ln.get("bold", default_bold)
        run.font.italic = ln.get("italic", False)
        run.font.color.rgb = ln.get("color", default_color)
        run.font.name = ln.get("font", font_name)
    return txBox


def add_entrance_animation(shape, delay_ms=0, duration_ms=500,
                            anim_type="appear"):
    """Add a basic entrance animation (Appear/Fade) via XML."""
    sp_id = shape.shape_id
    # We inject into slide timing
    slide = shape._element.getparent().getparent()
    timing = slide.find(qn("p:timing"))
    if timing is None:
        timing_xml = (
            '<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:tnLst><p:par>'
            '<p:cTn id="1" dur="indefinite" restart="whenNotActive" nodeType="tmRoot">'
            '<p:childTnLst><p:seq concurrent="1" nextAc="seek">'
            '<p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
            '<p:childTnLst/></p:cTn>'
            '<p:prevCondLst><p:cond evt="onPrevClick" delay="0">'
            '<p:tn/></p:cond></p:prevCondLst>'
            '<p:nextCondLst><p:cond evt="onNextClick" delay="0">'
            '<p:tn/></p:cond></p:nextCondLst>'
            '</p:seq></p:childTnLst></p:cTn>'
            '</p:par></p:tnLst>'
            '<p:bldLst/>'
            '</p:timing>'
        )
        timing = parse_xml(timing_xml)
        slide.append(timing)

    # Locate childTnLst of mainSeq (id=2)
    main_seq_ctn = timing.find(
        './/' + qn("p:seq") + '/' + qn("p:cTn") + '[@id="2"]'
    )
    if main_seq_ctn is None:
        return  # Can't inject

    child_list = main_seq_ctn.find(qn("p:childTnLst"))
    if child_list is None:
        child_list = etree.SubElement(main_seq_ctn, qn("p:childTnLst"))

    # Generate unique IDs
    existing = timing.findall('.//' + qn("p:cTn"))
    max_id = max((int(e.get("id", 0)) for e in existing), default=10)
    id_par    = max_id + 1
    id_ctn    = max_id + 2
    id_set    = max_id + 3
    id_effect = max_id + 4

    if anim_type == "fade":
        effect_xml = (
            f'<p:par xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
            f' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<p:cTn id="{id_par}" fill="hold">'
            f'<p:stCondLst><p:cond delay="{delay_ms}"/></p:stCondLst>'
            f'<p:childTnLst><p:par>'
            f'<p:cTn id="{id_ctn}" fill="hold" presetID="10" presetClass="entr" presetSubtype="0"'
            f' accel="0" decel="0" autoRev="0" restart="never" dur="{duration_ms}">'
            f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
            f'<p:childTnLst>'
            f'<p:animEffect xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
            f' transition="in" filter="fade">'
            f'<p:cBhvr><p:cTn id="{id_effect}" dur="{duration_ms}" fill="hold"/>'
            f'<p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl></p:cBhvr>'
            f'</p:animEffect>'
            f'</p:childTnLst></p:cTn>'
            f'</p:par></p:childTnLst></p:cTn></p:par>'
        )
    else:  # appear
        effect_xml = (
            f'<p:par xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            f'<p:cTn id="{id_par}" fill="hold">'
            f'<p:stCondLst><p:cond delay="{delay_ms}"/></p:stCondLst>'
            f'<p:childTnLst><p:par>'
            f'<p:cTn id="{id_ctn}" fill="hold" presetID="1" presetClass="entr" presetSubtype="0"'
            f' accel="0" decel="0" autoRev="0" restart="never" dur="{duration_ms}">'
            f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
            f'<p:childTnLst>'
            f'<p:set><p:cBhvr><p:cTn id="{id_set}" dur="1" fill="hold"/>'
            f'<p:tgtEl><p:spTgt spid="{sp_id}"/></p:tgtEl>'
            f'<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>'
            f'</p:cBhvr>'
            f'<p:to><p:strVal val="visible"/></p:to></p:set>'
            f'</p:childTnLst></p:cTn>'
            f'</p:par></p:childTnLst></p:cTn></p:par>'
        )
    par_el = parse_xml(effect_xml)
    child_list.append(par_el)


def matplotlib_to_stream(fig):
    buf = io.BytesIO()
    fig.savefig(buf, format="png", bbox_inches="tight", dpi=150,
                facecolor=fig.get_facecolor())
    buf.seek(0)
    return buf


def pil_to_stream(img):
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


# ─────────────────────────────────────────────────────────────────────────────
# CHART IMAGES via Matplotlib
# ─────────────────────────────────────────────────────────────────────────────

def chart_production_historique():
    """Bar chart: production historique d'huile d'olive 2018-2026."""
    years = ["2018", "2019", "2020", "2021", "2022", "2023", "2024", "2025-26*"]
    prod  = [130, 150, 170, 200, 120, 95, 90, 200]

    fig, ax = plt.subplots(figsize=(9, 4.5))
    fig.patch.set_facecolor("#FDF8EC")
    ax.set_facecolor("#FDF8EC")

    colors = []
    for i, p in enumerate(prod):
        if i == len(prod) - 1:
            colors.append("#D4A017")
        elif p < 100:
            colors.append("#C0392B")
        else:
            colors.append("#6A9A2A")

    bars = ax.bar(years, prod, color=colors, edgecolor="white", linewidth=0.8, width=0.6)

    for bar, val in zip(bars, prod):
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 3,
                f"{val}k", ha="center", va="bottom", fontsize=10,
                fontweight="bold", color="#3D6B10")

    ax.set_ylim(0, 240)
    ax.set_ylabel("Milliers de tonnes", fontsize=11, color="#3D6B10")
    ax.set_title("Production d'huile d'olive au Maroc (milliers de t)", 
                 fontsize=13, fontweight="bold", color="#3D6B10", pad=12)
    ax.tick_params(colors="#3D6B10")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#6A9A2A")
    ax.spines["bottom"].set_color("#6A9A2A")
    ax.yaxis.grid(True, color="#A8C85A", linewidth=0.5, linestyle="--")
    ax.set_axisbelow(True)

    green_patch = mpatches.Patch(color="#6A9A2A", label="Bonne campagne")
    red_patch   = mpatches.Patch(color="#C0392B", label="Sécheresse")
    gold_patch  = mpatches.Patch(color="#D4A017", label="Record 2025-26")
    ax.legend(handles=[green_patch, red_patch, gold_patch],
              fontsize=9, framealpha=0.7, loc="upper left")

    ax.text(6.5, 210, "* Prévision", fontsize=8, color="#888", style="italic")
    plt.tight_layout()
    return matplotlib_to_stream(fig), fig


def chart_regions():
    """Horizontal bar chart : répartition régionale."""
    regions = ["Fès-Meknès", "Marrakech-Safi", "Oriental", "Béni Mellal-\nKhénifra",
               "Rabat-Salé-\nKénitra", "Autres"]
    pcts = [27, 17, 13, 12, 9, 22]

    fig, ax = plt.subplots(figsize=(8, 4))
    fig.patch.set_facecolor("#1a3a08")
    ax.set_facecolor("#1a3a08")

    palette = ["#D4A017", "#6A9A2A", "#A8C85A", "#8FBF3A", "#5A8220", "#3D6B10"]
    y_pos = range(len(regions))
    bars = ax.barh(y_pos, pcts, color=palette, edgecolor="#1a3a08", linewidth=0.5)

    for bar, val in zip(bars, pcts):
        ax.text(bar.get_width() + 0.3, bar.get_y() + bar.get_height()/2,
                f"{val}%", va="center", fontsize=10,
                fontweight="bold", color="white")

    ax.set_yticks(y_pos)
    ax.set_yticklabels(regions, fontsize=10, color="white")
    ax.set_xlabel("Part de la production nationale (%)", fontsize=10, color="white")
    ax.set_title("Répartition régionale de la production oléicole", 
                 fontsize=12, fontweight="bold", color="#D4A017", pad=10)
    ax.tick_params(colors="white")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#6A9A2A")
    ax.spines["bottom"].set_color("#6A9A2A")
    ax.xaxis.grid(True, color="#2d5a10", linewidth=0.5)
    ax.set_axisbelow(True)
    ax.set_xlim(0, 35)
    plt.tight_layout()
    return matplotlib_to_stream(fig), fig


def chart_exports():
    """Pie chart : destinations des exportations."""
    labels = ["Union\nEuropéenne", "Espagne*", "États-Unis", "Autres pays"]
    sizes  = [45, 28, 12, 15]
    colors = ["#6A9A2A", "#D4A017", "#A8C85A", "#3D6B10"]
    explode = (0, 0.06, 0.06, 0)

    fig, ax = plt.subplots(figsize=(6, 5))
    fig.patch.set_facecolor("#FDF8EC")
    ax.set_facecolor("#FDF8EC")

    wedges, texts, autotexts = ax.pie(
        sizes, explode=explode, labels=labels, colors=colors,
        autopct="%1.0f%%", shadow=True, startangle=140,
        textprops={"fontsize": 10, "color": "#3D6B10"},
        pctdistance=0.75
    )
    for at in autotexts:
        at.set_fontweight("bold")
        at.set_fontsize(11)
        at.set_color("white")

    ax.set_title("Destinations des exportations 2025-26\n(~60 000 t disponibles)", 
                 fontsize=11, fontweight="bold", color="#3D6B10")
    ax.text(0, -1.45, "* En jan.-fév. 2026 : Maroc = 4ᵉ fournisseur de l'Espagne",
            ha="center", fontsize=8, color="#888", style="italic")
    plt.tight_layout()
    return matplotlib_to_stream(fig), fig


def chart_emplois():
    """Donut chart : emplois dans la filière."""
    labels = ["Cultivation\n& Récolte", "Trituration\n& Huileries", "Conditionnement\n& Export",
              "Services\n& Logistique"]
    sizes  = [60, 20, 12, 8]
    colors = ["#3D6B10", "#6A9A2A", "#A8C85A", "#D4A017"]

    fig, ax = plt.subplots(figsize=(5.5, 4.5))
    fig.patch.set_facecolor("#1a3a08")
    ax.set_facecolor("#1a3a08")

    wedges, texts, autotexts = ax.pie(
        sizes, labels=labels, colors=colors,
        autopct="%1.0f%%", startangle=90,
        wedgeprops={"width": 0.55},
        textprops={"fontsize": 9, "color": "white"},
        pctdistance=0.72
    )
    for at in autotexts:
        at.set_fontweight("bold")
        at.set_fontsize(10)
        at.set_color("white")

    ax.text(0, 0, "~300 000\nemplois", ha="center", va="center",
            fontsize=11, fontweight="bold", color="#D4A017")
    ax.set_title("Répartition des emplois dans la filière", 
                 fontsize=11, fontweight="bold", color="#D4A017")
    plt.tight_layout()
    return matplotlib_to_stream(fig), fig


def chart_prix():
    """Line chart : évolution du prix de l'huile d'olive au Maroc."""
    years = ["2020", "2021", "2022", "2023", "2024", "2025-26*"]
    prix  = [45, 50, 55, 80, 90, 70]

    fig, ax = plt.subplots(figsize=(8, 3.8))
    fig.patch.set_facecolor("#FDF8EC")
    ax.set_facecolor("#FDF8EC")

    ax.plot(years, prix, color="#3D6B10", linewidth=2.5, marker="o",
            markersize=8, markerfacecolor="#D4A017", markeredgecolor="#3D6B10",
            markeredgewidth=1.5)
    ax.fill_between(years, prix, alpha=0.15, color="#6A9A2A")

    for x, y in zip(years, prix):
        ax.annotate(f"{y} Dh/L", (x, y), textcoords="offset points",
                    xytext=(0, 10), ha="center", fontsize=9,
                    color="#3D6B10", fontweight="bold")

    ax.set_ylim(30, 110)
    ax.set_ylabel("Prix moyen (Dh/litre)", fontsize=10, color="#3D6B10")
    ax.set_title("Évolution du prix de l'huile d'olive sur le marché marocain",
                 fontsize=12, fontweight="bold", color="#3D6B10", pad=10)
    ax.tick_params(colors="#3D6B10")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#A8C85A")
    ax.spines["bottom"].set_color("#A8C85A")
    ax.yaxis.grid(True, color="#A8C85A", linewidth=0.5, linestyle="--")
    ax.set_axisbelow(True)
    ax.text(5, 55, "* Baisse de 20%\ngrâce à la récolte\nrecord", fontsize=8.5,
            color="#C0392B", style="italic", ha="center")
    plt.tight_layout()
    return matplotlib_to_stream(fig), fig


def chart_comparatif_mondial():
    """Horizontal bar chart : comparatif africain."""
    pays   = ["Tunisie", "Maroc", "Libye", "Algérie", "Égypte"]
    prod   = [330, 200, 45, 30, 25]
    colors = ["#A8C85A", "#D4A017", "#6A9A2A", "#5A8220", "#3D6B10"]

    fig, ax = plt.subplots(figsize=(7.5, 3.5))
    fig.patch.set_facecolor("#FDF8EC")
    ax.set_facecolor("#FDF8EC")

    bars = ax.barh(pays, prod, color=colors, edgecolor="white")
    for bar, val in zip(bars, prod):
        ax.text(bar.get_width() + 2, bar.get_y() + bar.get_height()/2,
                f"{val}k t", va="center", fontsize=10,
                fontweight="bold", color="#3D6B10")

    ax.set_xlabel("Production (milliers de tonnes)", fontsize=10, color="#3D6B10")
    ax.set_title("Principaux producteurs africains d'huile d'olive (2025-26)",
                 fontsize=11, fontweight="bold", color="#3D6B10", pad=10)
    ax.tick_params(colors="#3D6B10")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_xlim(0, 400)
    ax.xaxis.grid(True, color="#A8C85A", linewidth=0.5, linestyle="--")
    ax.set_axisbelow(True)
    plt.tight_layout()
    return matplotlib_to_stream(fig), fig


# ─────────────────────────────────────────────────────────────────────────────
# DÉCORATIONS PIL
# ─────────────────────────────────────────────────────────────────────────────

def make_olive_branch_image(width=120, height=300, bg=(61, 107, 16, 0)):
    """Dessine une branche d'olive stylisée en PIL."""
    img = Image.new("RGBA", (width, height), bg)
    draw = ImageDraw.Draw(img)

    # Tige principale
    stem_x = width // 2
    draw.line([(stem_x, height - 10), (stem_x, 10)], fill=(50, 90, 10, 200), width=4)

    # Feuilles (ellipses) — format [x0, y0, x1, y1] avec x0<=x1 et y0<=y1
    leaf_positions = [
        (stem_x - 35, int(height * 0.75), stem_x + 5,  int(height * 0.88)),
        (stem_x - 5,  int(height * 0.60), stem_x + 40, int(height * 0.72)),
        (stem_x - 38, int(height * 0.45), stem_x + 2,  int(height * 0.57)),
        (stem_x - 5,  int(height * 0.30), stem_x + 38, int(height * 0.42)),
        (stem_x - 30, int(height * 0.15), stem_x + 10, int(height * 0.27)),
    ]
    for lx0, ly0, lx1, ly1 in leaf_positions:
        draw.ellipse([lx0, ly0, lx1, ly1], fill=(106, 154, 42, 200))
        # veine centrale
        mid_y = (ly0 + ly1) // 2
        draw.line([(lx0, mid_y), (lx1, mid_y)],
                  fill=(50, 90, 10, 150), width=1)

    # Olives (cercles)
    olive_positions = [(stem_x - 20, int(height * 0.65)),
                       (stem_x + 18, int(height * 0.50)),
                       (stem_x - 18, int(height * 0.35))]
    for ox, oy in olive_positions:
        draw.ellipse([ox-8, oy-10, ox+8, oy+10], fill=(40, 80, 10, 220))
        draw.ellipse([ox-5, oy-7, ox+5, oy+7], fill=(60, 110, 20, 220))

    return img


def make_kpi_box_image(value, label, unit="", bg_color="#3D6B10",
                        text_color="#FFFFFF", accent_color="#D4A017",
                        width=320, height=160):
    """Crée une image de boîte KPI."""
    img = Image.new("RGBA", (width, height), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    r = 18
    # Fond arrondi
    bg = tuple(int(bg_color.lstrip("#")[i:i+2], 16) for i in (0, 2, 4)) + (230,)
    draw.rounded_rectangle([0, 0, width-1, height-1], radius=r, fill=bg)
    # Barre dorée en haut
    acc = tuple(int(accent_color.lstrip("#")[i:i+2], 16) for i in (0, 2, 4)) + (255,)
    draw.rectangle([0, 0, width-1, 6], fill=acc)

    # Valeur
    tc = tuple(int(text_color.lstrip("#")[i:i+2], 16) for i in (0, 2, 4))
    try:
        font_big = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", 52)
        font_sm  = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", 18)
        font_unit = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", 22)
    except Exception:
        font_big = ImageFont.load_default()
        font_sm  = font_big
        font_unit = font_big

    val_text = str(value)
    bbox = draw.textbbox((0, 0), val_text, font=font_big)
    tw = bbox[2] - bbox[0]
    draw.text(((width - tw) // 2, 20), val_text, font=font_big, fill=tc)

    if unit:
        ubbox = draw.textbbox((0, 0), unit, font=font_unit)
        uw = ubbox[2] - ubbox[0]
        draw.text(((width - uw) // 2, 82), unit, font=font_unit,
                  fill=tuple(int(accent_color.lstrip("#")[i:i+2], 16)
                             for i in (0, 2, 4)))

    lbbox = draw.textbbox((0, 0), label, font=font_sm)
    lw = lbbox[2] - lbbox[0]
    draw.text(((width - lw) // 2, height - 38), label, font=font_sm,
              fill=(220, 220, 220))
    return img


def make_timeline_image():
    """Image d'une frise chronologique des politiques agricoles."""
    width, height = 900, 200
    img = Image.new("RGBA", (width, height), (26, 58, 8, 255))
    draw = ImageDraw.Draw(img)

    try:
        font_b = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", 16)
        font_r = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", 13)
    except Exception:
        font_b = ImageFont.load_default()
        font_r = font_b

    # Ligne horizontale
    draw.line([(60, 100), (840, 100)], fill=(212, 160, 23), width=4)

    events = [
        (100, "2008", "Plan Maroc Vert\nlancé"),
        (310, "2015", "Extension\ndu verger\n+30%"),
        (510, "2020", "Génération\nGreen 2020-2030"),
        (700, "2025-26", "Record de\nproduction\n200 000 t"),
        (840, "2026+", "Montée en\ngamme Bio &\nExport"),
    ]

    for x, year, desc in events:
        # Point
        draw.ellipse([x-10, 90, x+10, 110], fill="#D4A017", outline="white", width=2)
        # Année
        bb = draw.textbbox((0, 0), year, font=font_b)
        tw = bb[2] - bb[0]
        draw.text((x - tw//2, 60), year, font=font_b, fill="#D4A017")
        # Desc
        for i, line in enumerate(desc.split("\n")):
            bb2 = draw.textbbox((0, 0), line, font=font_r)
            tw2 = bb2[2] - bb2[0]
            draw.text((x - tw2//2, 118 + i*16), line, font=font_r, fill="white")

    return img


# ─────────────────────────────────────────────────────────────────────────────
# CONSTRUCTION DE LA PRÉSENTATION
# ─────────────────────────────────────────────────────────────────────────────

def build_presentation():
    prs = Presentation()
    prs.slide_width  = Inches(13.33)
    prs.slide_height = Inches(7.5)

    blank_layout = prs.slide_layouts[6]  # totalement vide

    W = prs.slide_width
    H = prs.slide_height

    # ── PRÉ-CALCUL ─────────────────────────────────────────────────────────
    prod_stream, prod_fig     = chart_production_historique()
    region_stream, region_fig = chart_regions()
    export_stream, export_fig = chart_exports()
    emploi_stream, emploi_fig = chart_emplois()
    prix_stream, prix_fig     = chart_prix()
    world_stream, world_fig   = chart_comparatif_mondial()

    plt.close("all")

    # ════════════════════════════════════════════════════════════════════════
    # DIAPOSITIVE 1 — TITRE
    # ════════════════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)

    # Fond dégradé vert foncé → or
    set_slide_bg_gradient(slide, "1a3a08", "4a7a15")

    # Bande dorée en bas
    bot_band = add_rect(slide, 0, int(H * 0.88), W, int(H * 0.12),
                        fill_color=GOLD)

    # Bande dorée fine en haut
    top_band = add_rect(slide, 0, 0, W, Inches(0.06), fill_color=GOLD)

    # Branche olive déco gauche
    branch = make_olive_branch_image(120, 400, bg=(0, 0, 0, 0))
    branch_buf = pil_to_stream(branch)
    slide.shapes.add_picture(branch_buf, Inches(0.2), Inches(1.5),
                             Inches(1.0), Inches(4.0))

    # Branche olive déco droite (miroir)
    branch_r = branch.transpose(Image.FLIP_LEFT_RIGHT)
    branch_r_buf = pil_to_stream(branch_r)
    slide.shapes.add_picture(branch_r_buf, Inches(12.1), Inches(1.5),
                             Inches(1.0), Inches(4.0))

    # Cercle décoratif central (imitant un soleil / olive)
    sun = add_rect(slide, int(W/2 - Inches(1.1)), Inches(0.7),
                   Inches(2.2), Inches(2.2), fill_color=GOLD)
    sun.fill.solid()
    sun.fill.fore_color.rgb = GOLD

    # Sur-titre
    add_text_box(slide, "🫒  FILIÈRE OLÉICOLE MAROCAINE",
                 Inches(1.5), Inches(0.4), Inches(10.3), Inches(0.55),
                 font_size=18, bold=False, color=GOLD_LIGHT,
                 align=PP_ALIGN.CENTER)

    # Titre principal
    add_text_box(slide,
                 "L'Huile d'Olive\nau Maroc",
                 Inches(1.5), Inches(1.15), Inches(10.3), Inches(2.2),
                 font_size=52, bold=True, color=WHITE,
                 align=PP_ALIGN.CENTER)

    # Sous-titre
    add_text_box(slide,
                 "État des Lieux & Perspectives 2026",
                 Inches(1.5), Inches(3.4), Inches(10.3), Inches(0.7),
                 font_size=26, bold=False, italic=True, color=GOLD_LIGHT,
                 align=PP_ALIGN.CENTER)

    # Ligne dorée de séparation
    sep = add_rect(slide, Inches(3.5), Inches(4.15), Inches(6.3), Inches(0.04),
                   fill_color=GOLD)

    # Badges chiffres clés
    badges = [
        ("1,2 M ha", "De verger oléicole"),
        ("200 000 t", "Production 2025-26"),
        ("60 000 t", "Surplus exportable"),
    ]
    for i, (val, lbl) in enumerate(badges):
        x = Inches(1.6 + i * 3.5)
        add_text_box(slide, val, x, Inches(4.5), Inches(3.3), Inches(0.55),
                     font_size=20, bold=True, color=GOLD,
                     align=PP_ALIGN.CENTER)
        add_text_box(slide, lbl, x, Inches(5.0), Inches(3.3), Inches(0.4),
                     font_size=13, bold=False, color=WHITE,
                     align=PP_ALIGN.CENTER)

    # Pied de page
    add_text_box(slide,
                 "Sources : Le Matin • L'Observateur • APA News • Interprolive • COI  —  Juillet 2026",
                 Inches(0.5), Inches(6.95), Inches(12.3), Inches(0.45),
                 font_size=10, italic=True, color=OLIVE_DARK,
                 align=PP_ALIGN.CENTER)

    # ════════════════════════════════════════════════════════════════════════
    # DIAPOSITIVE 2 — SOMMAIRE
    # ════════════════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, CREAM)

    # Bande gauche
    add_rect(slide, 0, 0, Inches(0.5), H, fill_color=OLIVE_DARK)
    add_rect(slide, Inches(0.5), 0, Inches(0.08), H, fill_color=GOLD)

    # Titre
    add_text_box(slide, "Plan de la Présentation",
                 Inches(0.9), Inches(0.3), Inches(11.5), Inches(0.7),
                 font_size=30, bold=True, color=OLIVE_DARK,
                 align=PP_ALIGN.LEFT)

    sep = add_rect(slide, Inches(0.9), Inches(1.05), Inches(6), Inches(0.05),
                   fill_color=GOLD)

    items = [
        ("01", "Le Verger Oléicole Marocain",      "Superficie, variétés, régions"),
        ("02", "Production Record 2025-2026",       "Données de récolte, historique"),
        ("03", "Prix & Marché Local",               "Évolution des prix, consommation"),
        ("04", "Exportations & Marchés Mondiaux",   "Destinations, volumes, perspectives"),
        ("05", "Poids Socio-Économique",            "Emplois, revenus ruraux"),
        ("06", "Politiques Agricoles",              "Plan Maroc Vert, Génération Green"),
        ("07", "Défis & Perspectives 2026",         "Climat, qualité, positionnement"),
    ]
    for i, (num, title, sub) in enumerate(items):
        y = Inches(1.25 + i * 0.82)
        # Numéro
        nb = add_rect(slide, Inches(0.85), y, Inches(0.55), Inches(0.55),
                      fill_color=OLIVE_DARK)
        add_text_box(slide, num, Inches(0.85), y + Inches(0.05),
                     Inches(0.55), Inches(0.45),
                     font_size=13, bold=True, color=GOLD,
                     align=PP_ALIGN.CENTER)
        add_text_box(slide, title, Inches(1.55), y, Inches(6), Inches(0.38),
                     font_size=16, bold=True, color=OLIVE_DARK)
        add_text_box(slide, sub, Inches(1.55), y + Inches(0.35), Inches(6), Inches(0.35),
                     font_size=12, italic=True, color=CHARCOAL)

    # Image déco côté droit
    kpi = make_kpi_box_image("2026", "Données actualisées", "État des lieux",
                              bg_color="#3D6B10", text_color="#FFFFFF",
                              accent_color="#D4A017", width=320, height=160)
    kpi_buf = pil_to_stream(kpi)
    slide.shapes.add_picture(kpi_buf, Inches(9.5), Inches(2.0),
                              Inches(3.0), Inches(1.5))

    add_text_box(slide, "🫒", Inches(9.5), Inches(4.2), Inches(3.0), Inches(2.0),
                 font_size=90, align=PP_ALIGN.CENTER)

    # ════════════════════════════════════════════════════════════════════════
    # DIAPOSITIVE 3 — LE VERGER OLÉICOLE
    # ════════════════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg_gradient(slide, "1a3a08", "2d5a10")

    # Header
    add_rect(slide, 0, 0, W, Inches(1.2), fill_color=OLIVE_DARK)
    add_rect(slide, 0, Inches(1.2), W, Inches(0.06), fill_color=GOLD)

    add_text_box(slide, "01  |  Le Verger Oléicole Marocain",
                 Inches(0.5), Inches(0.15), Inches(12.3), Inches(0.7),
                 font_size=28, bold=True, color=WHITE)
    add_text_box(slide, "Structure, variétés et répartition du patrimoine oléicole national",
                 Inches(0.5), Inches(0.8), Inches(12.3), Inches(0.4),
                 font_size=14, italic=True, color=GOLD_LIGHT)

    # 4 KPI boxes
    kpis = [
        ("1,2 M", "hectares plantés", "65% des\nsuperficies arboricoles"),
        ("120 M", "arbres en production", "Dont +30% irrigués"),
        (">90%", "Picholine marocaine", "Variété locale dominante"),
        ("948", "unités de trituration", "Dont 2/3 à Fès-Meknès"),
    ]
    for i, (val, lbl, sub) in enumerate(kpis):
        x = Inches(0.4 + i * 3.2)
        box = add_rect(slide, x, Inches(1.45), Inches(3.0), Inches(2.2),
                       fill_color=RGBColor(0x2d, 0x5a, 0x10))
        add_rect(slide, x, Inches(1.45), Inches(3.0), Inches(0.08),
                 fill_color=GOLD)
        add_text_box(slide, val, x, Inches(1.65), Inches(3.0), Inches(0.9),
                     font_size=30, bold=True, color=GOLD,
                     align=PP_ALIGN.CENTER)
        add_text_box(slide, lbl, x, Inches(2.5), Inches(3.0), Inches(0.45),
                     font_size=13, bold=True, color=WHITE,
                     align=PP_ALIGN.CENTER)
        add_text_box(slide, sub, x, Inches(2.9), Inches(3.0), Inches(0.6),
                     font_size=11, italic=True, color=OLIVE_LIGHT,
                     align=PP_ALIGN.CENTER)

    # Graphique régions
    slide.shapes.add_picture(region_stream, Inches(0.4), Inches(3.9),
                              Inches(7.5), Inches(3.2))

    # Info complémentaire
    add_text_box_multiline(slide, [
        {"text": "🌿  Principales variétés", "size": 14, "bold": True, "color": GOLD},
        {"text": "• Picholine marocaine (>90%)", "size": 12, "color": WHITE, "spacing_before": 4},
        {"text": "• Haouzia  •  Menara", "size": 12, "color": WHITE},
        {"text": "• Arbequina (plantations modernes)", "size": 12, "color": WHITE},
        {"text": "• Dahbia  •  Rhouname", "size": 12, "color": WHITE},
        {"text": " ", "size": 6, "color": WHITE},
        {"text": "📍  Saison de récolte", "size": 14, "bold": True, "color": GOLD},
        {"text": "Octobre → Février", "size": 12, "color": WHITE, "spacing_before": 4},
    ], Inches(8.1), Inches(3.85), Inches(4.8), Inches(3.3),
       default_color=WHITE, align=PP_ALIGN.LEFT)

    # ════════════════════════════════════════════════════════════════════════
    # DIAPOSITIVE 4 — PRODUCTION RECORD 2025-2026
    # ════════════════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, CREAM)

    add_rect(slide, 0, 0, W, Inches(1.2), fill_color=OLIVE_DARK)
    add_rect(slide, 0, Inches(1.2), W, Inches(0.06), fill_color=GOLD)

    add_text_box(slide, "02  |  Production Record 2025-2026",
                 Inches(0.5), Inches(0.15), Inches(12.3), Inches(0.7),
                 font_size=28, bold=True, color=WHITE)
    add_text_box(slide, "Un rebond spectaculaire après trois campagnes difficiles",
                 Inches(0.5), Inches(0.8), Inches(12.3), Inches(0.4),
                 font_size=14, italic=True, color=GOLD_LIGHT)

    # Graphique principal
    slide.shapes.add_picture(prod_stream, Inches(0.4), Inches(1.4),
                              Inches(8.5), Inches(4.3))

    # KPIs à droite
    kpi_data = [
        ("2 000 000 t", "Récolte d'olives",   "#3D6B10"),
        ("200 000 t",   "Huile d'olive",       "#6A9A2A"),
        ("+122%",       "vs campagne 2023-24", "#D4A017"),
    ]
    for i, (val, lbl, col) in enumerate(kpi_data):
        y = Inches(1.5 + i * 1.7)
        box_img = make_kpi_box_image(val, lbl, "",
                                     bg_color=col, text_color="#FFFFFF",
                                     accent_color="#D4A017", width=330, height=140)
        box_buf = pil_to_stream(box_img)
        slide.shapes.add_picture(box_buf, Inches(9.2), y,
                                  Inches(3.8), Inches(1.6))

    # Note
    add_text_box(slide,
                 "⚠️  Les années 2022-2024 ont été marquées par une sécheresse sévère "
                 "réduisant la production de plus de 50%.",
                 Inches(0.4), Inches(5.85), Inches(12.5), Inches(0.5),
                 font_size=11, italic=True, color=RED_ACCENT)

    # ════════════════════════════════════════════════════════════════════════
    # DIAPOSITIVE 5 — PRIX & MARCHÉ LOCAL
    # ════════════════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg_gradient(slide, "1a3a08", "2d5a10")

    add_rect(slide, 0, 0, W, Inches(1.2), fill_color=OLIVE_DARK)
    add_rect(slide, 0, Inches(1.2), W, Inches(0.06), fill_color=GOLD)

    add_text_box(slide, "03  |  Prix & Marché Local",
                 Inches(0.5), Inches(0.15), Inches(12.3), Inches(0.7),
                 font_size=28, bold=True, color=WHITE)
    add_text_box(slide, "Baisse des prix grâce à l'abondance de la récolte 2025-26",
                 Inches(0.5), Inches(0.8), Inches(12.3), Inches(0.4),
                 font_size=14, italic=True, color=GOLD_LIGHT)

    # Graphique prix
    slide.shapes.add_picture(prix_stream, Inches(0.4), Inches(1.4),
                              Inches(7.8), Inches(3.5))

    # Faits clés à droite
    add_text_box_multiline(slide, [
        {"text": "📊  Marché national", "size": 16, "bold": True, "color": GOLD},
        {"text": " ", "size": 6, "color": WHITE},
        {"text": "Consommation nationale :", "size": 13, "bold": True, "color": WHITE,
         "spacing_before": 3},
        {"text": "~140 000 tonnes / an", "size": 18, "bold": True, "color": GOLD_LIGHT},
        {"text": " ", "size": 6, "color": WHITE},
        {"text": "Prix moyen 2025-26 :", "size": 13, "bold": True, "color": WHITE,
         "spacing_before": 3},
        {"text": "50 – 70 Dh / litre", "size": 18, "bold": True, "color": GOLD_LIGHT},
        {"text": "(baisse de 20% vs 2024)", "size": 11, "italic": True, "color": OLIVE_LIGHT},
        {"text": " ", "size": 6, "color": WHITE},
        {"text": "CA de la filière :", "size": 13, "bold": True, "color": WHITE,
         "spacing_before": 3},
        {"text": "7,4 à 11,6 Md Dh / an", "size": 16, "bold": True, "color": GOLD_LIGHT},
    ], Inches(8.5), Inches(1.45), Inches(4.4), Inches(4.5),
       default_color=WHITE, align=PP_ALIGN.LEFT)

    # Barre basse info
    add_rect(slide, 0, Inches(5.0), W, Inches(0.08), fill_color=GOLD)
    add_text_box_multiline(slide, [
        {"text": "🔑  Points clés", "size": 14, "bold": True, "color": GOLD},
        {"text": "• 84% de l'huile consommée sur le marché national  •  16% exportée", "size": 12,
         "color": WHITE, "spacing_before": 5},
        {"text": "• Le Maroc = 2ème producteur africain derrière la Tunisie", "size": 12,
         "color": WHITE},
        {"text": "• La filière génère ~7,4 Md Dh de chiffre d'affaires annuel", "size": 12,
         "color": WHITE},
    ], Inches(0.4), Inches(5.2), Inches(12.5), Inches(2.0),
       default_color=WHITE)

    # ════════════════════════════════════════════════════════════════════════
    # DIAPOSITIVE 6 — EXPORTATIONS
    # ════════════════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, CREAM)

    add_rect(slide, 0, 0, W, Inches(1.2), fill_color=OLIVE_DARK)
    add_rect(slide, 0, Inches(1.2), W, Inches(0.06), fill_color=GOLD)

    add_text_box(slide, "04  |  Exportations & Marchés Mondiaux",
                 Inches(0.5), Inches(0.15), Inches(12.3), Inches(0.7),
                 font_size=28, bold=True, color=WHITE)
    add_text_box(slide, "Le Maroc s'impose comme fournisseur clé en Europe et aux États-Unis",
                 Inches(0.5), Inches(0.8), Inches(12.3), Inches(0.4),
                 font_size=14, italic=True, color=GOLD_LIGHT)

    # Pie chart exports
    slide.shapes.add_picture(export_stream, Inches(0.4), Inches(1.4),
                              Inches(5.6), Inches(4.6))

    # Comparatif africain
    slide.shapes.add_picture(world_stream, Inches(6.4), Inches(1.35),
                              Inches(6.5), Inches(3.2))

    # Faits clés export
    add_text_box_multiline(slide, [
        {"text": "🌍  Temps forts Export 2026", "size": 14, "bold": True,
         "color": OLIVE_DARK, "spacing_before": 0},
        {"text": "• Surplus exportable : ~60 000 tonnes", "size": 12,
         "color": CHARCOAL, "spacing_before": 6},
        {"text": "• Espagne : Maroc = 4ème fournisseur (jan.-fév. 2026)", "size": 12,
         "color": CHARCOAL},
        {"text": "  +2 963 t exportées (vs 55 t l'année précédente !)", "size": 11,
         "italic": True, "color": RED_ACCENT},
        {"text": "• USA : part de marché en forte progression", "size": 12,
         "color": CHARCOAL},
        {"text": "  Avantage tarifaire vs UE, Tunisie & Turquie", "size": 11,
         "italic": True, "color": OLIVE_DARK},
        {"text": "• UE : principal débouché, segment Vierge Extra", "size": 12,
         "color": CHARCOAL},
        {"text": "• Potentiel 240 000 t de production en 2026", "size": 12,
         "bold": True, "color": OLIVE_DARK},
    ], Inches(6.4), Inches(4.7), Inches(6.5), Inches(2.7),
       default_color=CHARCOAL, align=PP_ALIGN.LEFT)

    # ════════════════════════════════════════════════════════════════════════
    # DIAPOSITIVE 7 — IMPACT SOCIO-ÉCONOMIQUE
    # ════════════════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg_gradient(slide, "1a3a08", "2d5a10")

    add_rect(slide, 0, 0, W, Inches(1.2), fill_color=OLIVE_DARK)
    add_rect(slide, 0, Inches(1.2), W, Inches(0.06), fill_color=GOLD)

    add_text_box(slide, "05  |  Poids Socio-Économique",
                 Inches(0.5), Inches(0.15), Inches(12.3), Inches(0.7),
                 font_size=28, bold=True, color=WHITE)
    add_text_box(slide, "L'olivier, pilier du monde rural marocain",
                 Inches(0.5), Inches(0.8), Inches(12.3), Inches(0.4),
                 font_size=14, italic=True, color=GOLD_LIGHT)

    # Donut emplois
    slide.shapes.add_picture(emploi_stream, Inches(0.4), Inches(1.4),
                              Inches(5.2), Inches(4.2))

    # Stats à droite
    stats = [
        ("~300 000",  "emplois directs\ndans la filière"),
        ("+200 000",  "emplois permanents\n(dont 25% femmes)"),
        ("50 – 57 M", "journées de travail / an"),
        ("13%",       "des journées agricoles\nnationales"),
    ]
    for i, (val, lbl) in enumerate(stats):
        xi = i % 2
        yi = i // 2
        x = Inches(5.9 + xi * 3.7)
        y = Inches(1.45 + yi * 2.15)
        bg = OLIVE_DARK if xi == 0 else RGBColor(0x2d, 0x5a, 0x10)
        box_bg = add_rect(slide, x, y, Inches(3.4), Inches(1.9), fill_color=bg)
        add_rect(slide, x, y, Inches(3.4), Inches(0.08), fill_color=GOLD)
        add_text_box(slide, val, x, y + Inches(0.15), Inches(3.4), Inches(0.85),
                     font_size=26, bold=True, color=GOLD,
                     align=PP_ALIGN.CENTER)
        add_text_box(slide, lbl, x, y + Inches(0.95), Inches(3.4), Inches(0.7),
                     font_size=12, color=WHITE, align=PP_ALIGN.CENTER)

    # Rôle social
    add_text_box_multiline(slide, [
        {"text": "🏘️  Rôle social majeur", "size": 13, "bold": True, "color": GOLD},
        {"text": "• Fixation des populations rurales", "size": 11, "color": WHITE,
         "spacing_before": 4},
        {"text": "• Lutte contre l'exode rural", "size": 11, "color": WHITE},
        {"text": "• Émancipation économique féminine", "size": 11, "color": WHITE},
    ], Inches(5.9), Inches(5.85), Inches(7.0), Inches(1.5),
       default_color=WHITE)

    # ════════════════════════════════════════════════════════════════════════
    # DIAPOSITIVE 8 — POLITIQUES AGRICOLES
    # ════════════════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide, CREAM)

    add_rect(slide, 0, 0, W, Inches(1.2), fill_color=OLIVE_DARK)
    add_rect(slide, 0, Inches(1.2), W, Inches(0.06), fill_color=GOLD)

    add_text_box(slide, "06  |  Politiques Agricoles",
                 Inches(0.5), Inches(0.15), Inches(12.3), Inches(0.7),
                 font_size=28, bold=True, color=WHITE)
    add_text_box(slide, "Deux stratégies nationales successives au service de la filière oléicole",
                 Inches(0.5), Inches(0.8), Inches(12.3), Inches(0.4),
                 font_size=14, italic=True, color=GOLD_LIGHT)

    # Frise chronologique
    timeline = make_timeline_image()
    tl_buf = pil_to_stream(timeline)
    slide.shapes.add_picture(tl_buf, Inches(0.4), Inches(1.4),
                              Inches(12.4), Inches(2.0))

    # Deux colonnes
    plans = [
        {
            "title": "Plan Maroc Vert (2008-2020)",
            "icon": "🌱",
            "color": OLIVE_DARK,
            "items": [
                "Extension du verger : +500 000 ha",
                "Modernisation des huileries",
                "Soutien aux coopératives",
                "Réhabilitation des systèmes d'irrigation",
                "Résultat : verger porté à 1,2 M ha",
            ]
        },
        {
            "title": "Génération Green (2020-2030)",
            "icon": "🚀",
            "color": RGBColor(0x2d, 0x5a, 0x10),
            "items": [
                "Emploi agricole pour la jeunesse",
                "Montée en gamme (Bio, AOP, IGP)",
                "Traçabilité & certification qualité",
                "Objectif : 240 000 t production",
                "Doublement des exportations",
            ]
        }
    ]
    for i, plan in enumerate(plans):
        x = Inches(0.4 + i * 6.5)
        bg = add_rect(slide, x, Inches(3.6), Inches(6.0), Inches(3.55),
                      fill_color=plan["color"])
        add_rect(slide, x, Inches(3.6), Inches(6.0), Inches(0.08),
                 fill_color=GOLD)
        add_text_box(slide, plan["icon"] + "  " + plan["title"],
                     x + Inches(0.15), Inches(3.7), Inches(5.7), Inches(0.55),
                     font_size=15, bold=True, color=GOLD)
        add_text_box_multiline(
            slide,
            [{"text": "• " + item, "size": 12, "color": WHITE, "spacing_before": 5}
             for item in plan["items"]],
            x + Inches(0.15), Inches(4.35), Inches(5.7), Inches(2.7),
            default_color=WHITE
        )

    # ════════════════════════════════════════════════════════════════════════
    # DIAPOSITIVE 9 — DÉFIS & PERSPECTIVES
    # ════════════════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg_gradient(slide, "1a3a08", "2d5a10")

    add_rect(slide, 0, 0, W, Inches(1.2), fill_color=OLIVE_DARK)
    add_rect(slide, 0, Inches(1.2), W, Inches(0.06), fill_color=GOLD)

    add_text_box(slide, "07  |  Défis & Perspectives 2026",
                 Inches(0.5), Inches(0.15), Inches(12.3), Inches(0.7),
                 font_size=28, bold=True, color=WHITE)
    add_text_box(slide, "Entre atouts considérables et enjeux structurels à relever",
                 Inches(0.5), Inches(0.8), Inches(12.3), Inches(0.4),
                 font_size=14, italic=True, color=GOLD_LIGHT)

    # Défis
    defis = [
        ("🌡️", "Stress hydrique", "Le changement climatique amplifie\nles cycles de sécheresse"),
        ("📉", "Volatilité des prix", "Fortes variations selon la récolte\nImpact sur revenus agriculteurs"),
        ("🏭", "Modernisation", "Nombreuses unités traditionnelles\nà moderniser (qualité huile)"),
        ("🌿", "Certification Bio", "Enjeu clé pour l'export UE/USA\nPart encore marginale"),
    ]
    for i, (icon, titre, desc) in enumerate(defis):
        x = Inches(0.4 + i * 3.2)
        add_rect(slide, x, Inches(1.45), Inches(3.0), Inches(2.2),
                 fill_color=RGBColor(0x2d, 0x5a, 0x10))
        add_rect(slide, x, Inches(1.45), Inches(3.0), Inches(0.08),
                 fill_color=RED_ACCENT)
        add_text_box(slide, icon, x, Inches(1.55), Inches(3.0), Inches(0.6),
                     font_size=26, align=PP_ALIGN.CENTER)
        add_text_box(slide, titre, x, Inches(2.1), Inches(3.0), Inches(0.45),
                     font_size=13, bold=True, color=GOLD,
                     align=PP_ALIGN.CENTER)
        add_text_box(slide, desc, x, Inches(2.5), Inches(3.0), Inches(0.9),
                     font_size=11, italic=True, color=WHITE,
                     align=PP_ALIGN.CENTER)

    # Opportunités
    add_rect(slide, 0, Inches(3.9), W, Inches(0.06), fill_color=GOLD)
    add_text_box(slide, "✨  Opportunités Clés pour 2026",
                 Inches(0.5), Inches(4.0), Inches(12.0), Inches(0.5),
                 font_size=18, bold=True, color=GOLD)

    opps = [
        ("📈", "Hausse production\n→ 200 000+ t",  "Surplus record disponible\npour l'export"),
        ("🇺🇸", "Marché américain", "Avantage tarifaire\nnouvelle donne 2025"),
        ("🇪🇸", "Espagne & UE", "4ème fournisseur\nde l'Espagne en 2026"),
        ("🌱", "Segment Bio", "Forte demande mondiale\nPrix premium"),
    ]
    for i, (icon, titre, desc) in enumerate(opps):
        x = Inches(0.4 + i * 3.2)
        y = Inches(4.6)
        add_rect(slide, x, y, Inches(3.0), Inches(2.5),
                 fill_color=OLIVE_DARK)
        add_rect(slide, x, y, Inches(3.0), Inches(0.08),
                 fill_color=GOLD)
        add_text_box(slide, icon, x, y + Inches(0.1), Inches(3.0), Inches(0.6),
                     font_size=26, align=PP_ALIGN.CENTER)
        add_text_box(slide, titre, x, y + Inches(0.65), Inches(3.0), Inches(0.55),
                     font_size=12, bold=True, color=GOLD,
                     align=PP_ALIGN.CENTER)
        add_text_box(slide, desc, x, y + Inches(1.15), Inches(3.0), Inches(0.7),
                     font_size=11, color=WHITE, align=PP_ALIGN.CENTER)

    # ════════════════════════════════════════════════════════════════════════
    # DIAPOSITIVE 10 — CONCLUSION
    # ════════════════════════════════════════════════════════════════════════
    slide = prs.slides.add_slide(blank_layout)
    set_slide_bg_gradient(slide, "1a3a08", "4a7a15")

    add_rect(slide, 0, 0, W, Inches(0.06), fill_color=GOLD)
    add_rect(slide, 0, int(H - Inches(0.06)), W, Inches(0.06), fill_color=GOLD)

    # Titre
    add_text_box(slide, "Conclusion",
                 Inches(0.5), Inches(0.35), Inches(12.3), Inches(0.7),
                 font_size=36, bold=True, color=GOLD,
                 align=PP_ALIGN.CENTER)

    add_rect(slide, Inches(3.5), Inches(1.1), Inches(6.3), Inches(0.05),
             fill_color=GOLD)

    # Message principal
    add_text_box(slide,
                 "Le Maroc confirme en 2026 son statut de puissance oléicole émergente.",
                 Inches(0.8), Inches(1.25), Inches(11.7), Inches(0.65),
                 font_size=20, bold=True, color=WHITE,
                 align=PP_ALIGN.CENTER)

    # 4 points de conclusion
    conclusions = [
        ("🏆", "Leader africain", "2ème producteur africain avec\n200 000 t d'huile d'olive"),
        ("💰", "Valeur économique", "7,4 à 11,6 milliards DH\nde chiffre d'affaires annuel"),
        ("🌍", "Rayonnement mondial", "4ème fournisseur de l'Espagne\nPercée sur le marché USA"),
        ("🔮", "Avenir prometteur", "Objectif 240 000 t\nSégment Bio & Premium"),
    ]
    for i, (icon, titre, desc) in enumerate(conclusions):
        x = Inches(0.4 + i * 3.2)
        y = Inches(2.05)
        bg_c = [OLIVE_DARK, RGBColor(0x2d, 0x5a, 0x10), OLIVE_DARK,
                RGBColor(0x2d, 0x5a, 0x10)][i]
        add_rect(slide, x, y, Inches(3.0), Inches(2.4), fill_color=bg_c)
        add_rect(slide, x, y, Inches(3.0), Inches(0.08), fill_color=GOLD)
        add_text_box(slide, icon, x, y + Inches(0.12), Inches(3.0), Inches(0.7),
                     font_size=30, align=PP_ALIGN.CENTER)
        add_text_box(slide, titre, x, y + Inches(0.82), Inches(3.0), Inches(0.5),
                     font_size=14, bold=True, color=GOLD,
                     align=PP_ALIGN.CENTER)
        add_text_box(slide, desc, x, y + Inches(1.28), Inches(3.0), Inches(0.85),
                     font_size=12, color=WHITE, align=PP_ALIGN.CENTER)

    # Message final
    add_rect(slide, 0, Inches(4.65), W, Inches(0.08), fill_color=GOLD)

    add_text_box(slide,
                 "La filière oléicole représente bien plus qu'un secteur agricole : "
                 "elle est le symbole d'une agriculture\nmarocaine résiliente, inclusive et tournée vers les marchés internationaux.",
                 Inches(0.8), Inches(4.85), Inches(11.7), Inches(1.0),
                 font_size=14, italic=True, color=CREAM,
                 align=PP_ALIGN.CENTER)

    # Emojis décoratifs
    add_text_box(slide, "🫒  🌿  🇲🇦  🌍",
                 Inches(2.5), Inches(5.95), Inches(8.3), Inches(0.8),
                 font_size=36, align=PP_ALIGN.CENTER)

    # Sources
    add_text_box(slide,
                 "Sources : Le Matin • L'Observateur • APA News • Agence Ecofin • Olive Oil Times • "
                 "Morocco World News • Interprolive • Ministère de l'Agriculture du Maroc • COI",
                 Inches(0.5), Inches(7.1), Inches(12.3), Inches(0.4),
                 font_size=9, italic=True, color=OLIVE_LIGHT,
                 align=PP_ALIGN.CENTER)

    return prs


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    output_path = os.path.join(
        os.path.dirname(os.path.abspath(__file__)),
        "HuileOlive_Maroc_2026.pptx"
    )
    print("🫒  Génération de la présentation PowerPoint...")
    prs = build_presentation()
    prs.save(output_path)
    print(f"✅  Présentation enregistrée : {output_path}")
    size_mb = os.path.getsize(output_path) / 1024 / 1024
    print(f"📦  Taille du fichier : {size_mb:.2f} Mo")
