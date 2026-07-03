from pathlib import Path
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import matplotlib.pyplot as plt

ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "presentations"
ASSET_DIR = OUT_DIR / "assets"
ASSET_DIR.mkdir(parents=True, exist_ok=True)


def add_background(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_title(slide, title, subtitle=None, title_color=RGBColor(0x1B, 0x4F, 0x2D)):
    title_box = slide.shapes.add_textbox(Inches(0.6), Inches(0.3), Inches(8.8), Inches(0.8))
    tf = title_box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = title
    run.font.size = Pt(26)
    run.font.bold = True
    run.font.name = "Calibri"
    run.font.color.rgb = title_color
    if subtitle:
        sub_box = slide.shapes.add_textbox(Inches(0.6), Inches(0.95), Inches(8.8), Inches(0.4))
        sf = sub_box.text_frame
        sf.clear()
        p2 = sf.paragraphs[0]
        p2.alignment = PP_ALIGN.LEFT
        run2 = p2.add_run()
        run2.text = subtitle
        run2.font.size = Pt(12)
        run2.font.name = "Calibri"
        run2.font.color.rgb = RGBColor(0x4A, 0x4A, 0x4A)


def add_footer(slide, text):
    box = slide.shapes.add_textbox(Inches(0.6), Inches(6.9), Inches(12), Inches(0.3))
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    run = p.add_run()
    run.text = text
    run.font.size = Pt(10)
    run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)
    run.font.name = "Calibri"


def add_bullet_list(slide, bullets, left=0.8, top=1.6, width=4.8, height=3.8, font_size=20):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.clear()
    for i, bullet in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = bullet
        p.level = 0
        p.alignment = PP_ALIGN.LEFT
        p.font.size = Pt(font_size)
        p.font.name = "Calibri"
        p.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
        p.bullet = True


def set_shape_style(shape, fill_color, line_color):
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.color.rgb = line_color


def add_icon_card(slide, x, y, title, body, color):
    s = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(2.5), Inches(1.6))
    set_shape_style(s, color, color)
    s.shadow.inherit = False

    tx = slide.shapes.add_textbox(Inches(x + 0.15), Inches(y + 0.15), Inches(2.2), Inches(1.1))
    tf = tx.text_frame
    tf.clear()
    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.LEFT
    run1 = p1.add_run()
    run1.text = title
    run1.font.bold = True
    run1.font.size = Pt(16)
    run1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.LEFT
    run2 = p2.add_run()
    run2.text = body
    run2.font.size = Pt(10)
    run2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)


def make_cover_art(path):
    img = Image.new("RGB", (1600, 1000), (253, 247, 233))
    draw = ImageDraw.Draw(img)
    draw.ellipse((220, 180, 700, 760), fill=(136, 172, 92))
    draw.ellipse((1080, 240, 1360, 640), fill=(211, 179, 60))
    draw.rectangle((880, 320, 1320, 620), fill=(111, 84, 25))
    draw.rounded_rectangle((1100, 120, 1420, 520), radius=40, fill=(255, 255, 255))
    draw.line((1180, 180, 1180, 500), fill=(111, 84, 25), width=20)
    draw.line((1260, 180, 1260, 500), fill=(111, 84, 25), width=20)
    draw.rectangle((1180, 200, 1260, 470), fill=(255, 255, 255))
    draw.ellipse((290, 260, 540, 520), fill=(255, 255, 255))
    draw.ellipse((330, 310, 500, 480), fill=(110, 159, 73))
    draw.ellipse((340, 325, 490, 475), fill=(255, 255, 255))
    draw.polygon([(340, 380), (380, 250), (420, 380), (400, 380), (440, 510), (360, 460), (320, 520), (310, 420)], fill=(88, 130, 47))
    img.save(path)


def make_map_art(path):
    img = Image.new("RGB", (1600, 900), (247, 250, 241))
    draw = ImageDraw.Draw(img)
    points = [(300, 250), (420, 220), (600, 260), (640, 360), (560, 470), (420, 460), (320, 380)]
    draw.polygon(points, fill=(130, 173, 81))
    draw.line(points + [points[0]], fill=(75, 109, 47), width=8)
    draw.ellipse((1100, 130, 1460, 480), fill=(255, 255, 255))
    draw.rectangle((1120, 160, 1420, 460), fill=(255, 255, 255))
    draw.line((1140, 180, 1400, 440), fill=(152, 196, 83), width=8)
    draw.line((1160, 440, 1400, 200), fill=(152, 196, 83), width=8)
    img.save(path)


def make_chart(path, title, labels, values, colors):
    plt.figure(figsize=(6, 3.2), dpi=200)
    bars = plt.bar(labels, values, color=colors, edgecolor='none')
    plt.ylim(0, max(values) * 1.2)
    plt.title(title, fontsize=9, pad=6)
    for bar, value in zip(bars, values):
        plt.text(bar.get_x() + bar.get_width() / 2, value + 0.8, f'{value}', ha='center', va='bottom', fontsize=7)
    plt.tight_layout()
    plt.savefig(path, bbox_inches='tight', facecolor='white')
    plt.close()


def add_image(slide, path, left, top, width, height):
    slide.shapes.add_picture(str(path), Inches(left), Inches(top), width=Inches(width), height=Inches(height))


make_cover_art(ASSET_DIR / "cover.png")
make_map_art(ASSET_DIR / "map.png")
make_chart(ASSET_DIR / "production.png", "Production estimée d’huile d’olive (tonnes)", ["2024/25", "2025/26"], [90, 180], ['#9f4d00', '#5a8f2b'])
make_chart(ASSET_DIR / "exports.png", "Exportations d’huile d’olive (tonnes)", ["Jan–Jun 2024", "Jan–Sep 2025", "Oct 2025–Mar 2026"], [8498, 10500, 10312], ['#b5651d', '#5a8f2b', '#7b4b2a'])

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, RGBColor(0xF7, 0xF2, 0xE4))
slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.18)).fill.solid()
slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(7.32), Inches(13.333), Inches(0.18)).fill.solid()
add_image(slide, ASSET_DIR / "cover.png", 7.3, 0.7, 5.2, 4.8)
box = slide.shapes.add_textbox(Inches(0.8), Inches(1.0), Inches(5.8), Inches(3.7))
tf = box.text_frame
tf.clear()
p1 = tf.paragraphs[0]
p1.alignment = PP_ALIGN.LEFT
run1 = p1.add_run()
run1.text = "L’huile d’olive au Maroc"
run1.font.size = Pt(30)
run1.font.bold = True
run1.font.name = "Calibri"
run1.font.color.rgb = RGBColor(0x1B, 0x4F, 0x2D)
p2 = tf.add_paragraph()
p2.alignment = PP_ALIGN.LEFT
run2 = p2.add_run()
run2.text = "Évolution, compétitivité et enjeux de la filière en 2025/2026"
run2.font.size = Pt(18)
run2.font.name = "Calibri"
run2.font.color.rgb = RGBColor(0x4A, 0x4A, 0x4A)
p3 = tf.add_paragraph()
p3.alignment = PP_ALIGN.LEFT
run3 = p3.add_run()
run3.text = "Données récentes et tendances observées sur le marché marocain"
run3.font.size = Pt(13)
run3.font.name = "Calibri"
run3.font.color.rgb = RGBColor(0x6A, 0x6A, 0x6A)
add_footer(slide, "Présentation réalisée en français | Source : information économique récente et publications sectorielles")

slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, RGBColor(0xFB, 0xFA, 0xF4))
add_title(slide, "Pourquoi le Maroc compte dans la filière", "Un secteur stratégique pour l’agriculture, l’emploi et les exportations")
add_icon_card(slide, 0.7, 1.6, "1. Surface", "Plus d’un million d’hectares d’oliveraies au Maroc", RGBColor(0x7A, 0xA6, 0x2E))
add_icon_card(slide, 3.4, 1.6, "2. Production", "Un acteur majeur de l’huile d’olive dans la région", RGBColor(0xC6, 0x7B, 0x2A))
add_icon_card(slide, 6.1, 1.6, "3. Qualité", "Une image forte liée à la Picholine marocaine", RGBColor(0x6D, 0x8B, 0x3A))
add_icon_card(slide, 8.8, 1.6, "4. Export", "Le secteur soutient la balance commerciale agricole", RGBColor(0x8D, 0x51, 0x1A))
add_image(slide, ASSET_DIR / "map.png", 0.8, 3.5, 5.5, 2.8)
add_bullet_list(slide, [
    "L’olivier est au cœur de l’agriculture marocaine dans plusieurs régions du centre et du nord.",
    "La filière crée de la valeur à travers la récolte, le conditionnement et la transformation.",
    "La qualité du produit est un atout pour la différenciation sur les marchés internationaux.",
], left=7.0, top=3.6, width=5.2, height=2.4, font_size=17)
add_footer(slide, "Le Maroc combine tradition, volumes et qualité")

slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, RGBColor(0xF7, 0xF8, 0xEE))
add_title(slide, "État actuel de la filière (2025/2026)", "Une reprise marquée après la campagne plus difficile de 2024/2025")
add_bullet_list(slide, [
    "Après une année 2024/2025 affectée par la sécheresse, la production a reculé à environ 90 000 tonnes d’huile d’olive.",
    "Pour la campagne 2025/2026, plusieurs estimations pointent vers un rebond à 160 000–200 000 tonnes d’huile d’olive.",
    "Le volume d’olives récoltées pourrait dépasser 2 millions de tonnes, selon les projections récentes du secteur.",
    "Le rebond est lié à une amélioration des conditions climatiques et à une meilleure productivité locale.",
], left=0.7, top=1.4, width=6.2, height=3.6, font_size=17)
add_image(slide, ASSET_DIR / "production.png", 7.1, 1.2, 5.2, 3.2)
shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(7.2), Inches(4.9), Inches(5.0), Inches(1.2))
set_shape_style(shape, RGBColor(0xE6, 0xF1, 0xD8), RGBColor(0x5A, 0x8F, 0x2B))
text = slide.shapes.add_textbox(Inches(7.45), Inches(5.05), Inches(4.6), Inches(0.8)).text_frame
text.clear()
p = text.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
run = p.add_run()
run.text = "Point clé : la production repart à la hausse après la contrainte climatique de 2024/2025"
run.font.size = Pt(15)
run.font.bold = True
run.font.color.rgb = RGBColor(0x3A, 0x57, 0x1A)
add_footer(slide, "Campagne 2025/2026 : une reprise attendue")

slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, RGBColor(0xF9, 0xF4, 0xE9))
add_title(slide, "Les exportations accélèrent", "Le Maroc renforce sa présence sur les marchés extérieurs")
add_image(slide, ASSET_DIR / "exports.png", 0.8, 1.4, 5.5, 3.2)
add_bullet_list(slide, [
    "Entre janvier et juin 2024, le Maroc avait exporté environ 8 498 tonnes d’huile d’olive brute et raffinée.",
    "Entre janvier et septembre 2025, le volume exporté avait déjà atteint environ 10 500 tonnes.",
    "Sur la période octobre 2025–mars 2026, des flux très soutenus ont été observés vers l’Europe, avec environ 10 312 tonnes.",
    "Le potentiel exportable de la campagne pourrait se chiffrer autour de 60 000 tonnes, selon certains scénarios du secteur.",
], left=6.8, top=1.4, width=5.8, height=4.2, font_size=16)
shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(6.8), Inches(5.8), Inches(5.8), Inches(0.9))
set_shape_style(shape, RGBColor(0xF2, 0xE3, 0xC3), RGBColor(0xA0, 0x59, 0x16))
text = slide.shapes.add_textbox(Inches(7.0), Inches(5.95), Inches(5.2), Inches(0.6)).text_frame
text.clear()
p = text.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
run = p.add_run()
run.text = "Le marché extérieur devient un moteur de croissance plus visible"
run.font.size = Pt(15)
run.font.bold = True
run.font.color.rgb = RGBColor(0x7A, 0x3C, 0x0F)
add_footer(slide, "La hausse des exportations confirme l’attractivité du produit marocain")

slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, RGBColor(0xFA, 0xFC, 0xF5))
add_title(slide, "Défis et opportunités", "Le secteur peut gagner en résilience et en valeur ajoutée")
add_icon_card(slide, 0.8, 1.6, "Sécheresse", "Le climat reste un risque majeur pour les rendements", RGBColor(0x5B, 0x7F, 0x2D))
add_icon_card(slide, 3.4, 1.6, "Eau", "L’irrigation et la gestion de l’eau sont essentielles", RGBColor(0x4A, 0x8C, 0xB5))
add_icon_card(slide, 6.0, 1.6, "Qualité", "Le positionnement premium est un levier de marge", RGBColor(0xB3, 0x71, 0x1A))
add_icon_card(slide, 8.6, 1.6, "Transformation", "L’emballage, la marque et la valeur ajoutée sont clés", RGBColor(0x7A, 0x4B, 0x1F))
add_bullet_list(slide, [
    "Le maintien d’une production régulière nécessite une meilleure adaptation au changement climatique.",
    "L’innovation dans les variétés, la fertilisation et la logistique peut renforcer la compétitivité.",
    "Le passage d’un produit de commodité à une offre différenciée améliore la rentabilité.",
], left=0.8, top=3.8, width=7.0, height=2.0, font_size=18)
shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.CHEVRON, Inches(9.2), Inches(3.8), Inches(3.2), Inches(1.8))
set_shape_style(shape, RGBColor(0xE7, 0xF1, 0xD6), RGBColor(0x4B, 0x69, 0x1D))
text = slide.shapes.add_textbox(Inches(9.45), Inches(4.1), Inches(2.7), Inches(1.2)).text_frame
text.clear()
p = text.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
run = p.add_run()
run.text = "Le futur passe par la qualité, la résilience et la transformation"
run.font.size = Pt(14)
run.font.bold = True
run.font.color.rgb = RGBColor(0x4B, 0x69, 0x1D)
add_footer(slide, "Un secteur en mouvement, avec des marges de progrès importantes")

slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, RGBColor(0xF2, 0xF7, 0xE8))
add_title(slide, "Durabilité et qualité", "Des leviers pour sécuriser la filière")
add_bullet_list(slide, [
    "La gestion durable des oliveraies est essentielle pour préserver les sols et la ressource en eau.",
    "Les pratiques de fertilisation raisonnée et de lutte intégrée soutiennent la productivité.",
    "La certification, la traçabilité et l’image de marque renforcent la confiance des acheteurs.",
    "L’huile d’olive marocaine peut mieux valoriser ses atouts territoriaux et ses savoir-faire.",
], left=0.8, top=1.5, width=6.6, height=3.8, font_size=17)
add_image(slide, ASSET_DIR / "cover.png", 7.8, 1.4, 4.4, 3.9)
shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(5.6), Inches(6.4), Inches(1.0))
set_shape_style(shape, RGBColor(0xD7, 0xE7, 0xBE), RGBColor(0x4E, 0x73, 0x1E))
text = slide.shapes.add_textbox(Inches(1.0), Inches(5.78), Inches(6.0), Inches(0.6)).text_frame
text.clear()
p = text.paragraphs[0]
p.alignment = PP_ALIGN.LEFT
run = p.add_run()
run.text = "La qualité doit aller de pair avec une production plus responsable"
run.font.size = Pt(16)
run.font.bold = True
run.font.color.rgb = RGBColor(0x3F, 0x58, 0x1A)
add_footer(slide, "Durabilité, qualité et compétitivité sont désormais liés")

slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide, RGBColor(0xFA, 0xF7, 0xEA))
add_title(slide, "Conclusion", "Le Maroc dispose d’un fort potentiel pour renforcer sa position")
add_bullet_list(slide, [
    "Le secteur affiche une reprise nette après une campagne difficile en 2024/2025.",
    "Les exportations se renforcent et la filière retrouve de l’élan.",
    "La qualité, la durabilité et la transformation restent les moteurs de la prochaine étape.",
    "Pour 2026, la vigilance sur le climat et la compétitivité restera déterminante.",
], left=0.8, top=1.6, width=7.2, height=3.4, font_size=19)
shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, Inches(9.4), Inches(1.8), Inches(2.7), Inches(2.4))
set_shape_style(shape, RGBColor(0xD0, 0x95, 0x1B), RGBColor(0x6D, 0x4D, 0x0B))
text = slide.shapes.add_textbox(Inches(9.7), Inches(2.4), Inches(2.2), Inches(1.2)).text_frame
text.clear()
p = text.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
run = p.add_run()
run.text = "À suivre"
run.font.size = Pt(18)
run.font.bold = True
run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
out_path = OUT_DIR / "huile_d_olive_maroc_2026.pptx"
prs.save(out_path)
print(f"Presentation created: {out_path}")
