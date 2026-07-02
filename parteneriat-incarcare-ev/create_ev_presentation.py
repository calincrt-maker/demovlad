#!/usr/bin/env python3
import sys
import os
import re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

print("=== START POWERPOINT COMPILER (HLM EV PARTNERSHIP) ===")

# Paths setup
paths_to_try = [
    os.path.expanduser("~/Desktop/Prezentări proiecte speciale - copie"),
    os.path.expanduser("~/Desktop/Prezentări proiecte speciale - copie"),
    os.path.expanduser("~/Downloads"),
    os.getcwd()
]

base_dir = None
for p in paths_to_try:
    if os.path.exists(p):
        base_dir = p
        break

if not base_dir:
    print("Eroare: Nu s-a putut găsi dosarul de lucru.")
    sys.exit(1)

# Constants
OUTPUT_PATH = os.path.join(base_dir, "Parteneriat_Incarcare_EV_Nibiru.pptx")

# Color Palette (HLM Brand Book inspired: Worn Gray, Soft Charcoal, Brand Yellow, Accent Glow)
BG_COLOR = (248, 249, 250)         # #F8F9FA (soft gray-white background)
ACCENT_COLOR = (28, 28, 30)         # #1C1C1E (very dark charcoal headers)
TEXT_WHITE = (28, 28, 30)          # Used for high contrast text on light bg
TEXT_LIGHT = (44, 44, 46)          # #2C2C2E (dark gray body text)
TEXT_MUTED = (142, 142, 147)       # #8E8E93 (secondary gray labels/mono text)
CARD_BG = (255, 255, 255)          # #FFFFFF (clean white cards)
CARD_BORDER = (229, 229, 234)      # #E5E5EA (subtle borders)
VIP_CARD_BG = (38, 37, 38)         # #262526 (dark metal plate for commercial cards)

# Try to parse active names from HTML
html_texts = {}
html_file_to_read = None
# We try to read from parteneriat_incarcare_ev_salvat.html first (contains user local edits)
search_paths = [
    os.path.join(base_dir, "parteneriat_incarcare_ev_salvat.html"),
    os.path.join(base_dir, "parteneriat_incarcare_ev.html")
]

for p in search_paths:
    if os.path.exists(p):
        html_file_to_read = p
        break

if html_file_to_read:
    print(f"Se citesc modificările din fișierul HTML: {html_file_to_read}")
    try:
        with open(html_file_to_read, "r", encoding="utf-8") as f:
            html_content = f.read()
        
        # Clean helper
        def clean_tags(text):
            text = re.sub(r'<br\s*/?>', '\n', text)
            text = re.sub(r'<[^>]+>', '', text)
            return text.strip()

        # Parse contacts
        contact_names = re.findall(r'class="contact-name"[^>]*>(.*?)</div>', html_content)
        contact_roles = re.findall(r'class="contact-role"[^>]*>(.*?)</div>', html_content)
        contact_emails = re.findall(r'class="contact-email"[^>]*>(.*?)</a>', html_content)
        
        if len(contact_names) >= 2:
            html_texts["name1"] = clean_tags(contact_names[0])
            html_texts["name2"] = clean_tags(contact_names[1])
        if len(contact_roles) >= 2:
            html_texts["role1"] = clean_tags(contact_roles[0])
            html_texts["role2"] = clean_tags(contact_roles[1])
        if len(contact_emails) >= 2:
            html_texts["email1"] = clean_tags(contact_emails[0])
            html_texts["email2"] = clean_tags(contact_emails[1])
    except Exception as e:
        print(f"Atenție: Nu s-au putut extrage datele dinamice din HTML: {e}")

# Initialize presentation (16:9 widescreen)
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# Helper functions for shapes and styling
def set_background(slide):
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(*BG_COLOR)

def add_custom_textbox(slide, left, top, width, height, paragraphs_data):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    
    for i, p_data in enumerate(paragraphs_data):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
            
        align = p_data[0].get('align', PP_ALIGN.LEFT) if p_data else PP_ALIGN.LEFT
        p.alignment = align
        
        space_after = p_data[0].get('space_after', 0) if p_data else 0
        if space_after:
            p.space_after = Pt(space_after)
            
        space_before = p_data[0].get('space_before', 0) if p_data else 0
        if space_before:
            p.space_before = Pt(space_before)
            
        line_spacing = p_data[0].get('line_spacing', 0) if p_data else 0
        if line_spacing:
            p.line_spacing = line_spacing
            
        for run_data in p_data:
            run = p.add_run()
            run.text = run_data['text']
            if 'font' in run_data:
                run.font.name = run_data['font']
            if 'size' in run_data:
                run.font.size = Pt(run_data['size'])
            if 'bold' in run_data:
                run.font.bold = run_data['bold']
            if 'italic' in run_data:
                run.font.italic = run_data['italic']
            if 'color' in run_data:
                run.font.color.rgb = RGBColor(*run_data['color'])
    return txBox

def add_card(slide, left, top, width, height, fill_color, border_color, border_width_pt=1):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(*fill_color)
    if border_color:
        shape.line.color.rgb = RGBColor(*border_color)
        shape.line.width = Pt(border_width_pt)
    else:
        shape.line.color.rgb = RGBColor(*fill_color)
    return shape

def add_slide_header(slide, tag_text, title_text, subtitle_text=None, line_long=True):
    add_custom_textbox(slide, Inches(0.8), Inches(0.4), Inches(11.7), Inches(0.3), [
        [ {'text': tag_text, 'font': 'Consolas', 'size': 10.5, 'bold': True, 'color': TEXT_MUTED} ]
    ])
    line_width = Inches(11.733) if line_long else Inches(5.0)
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(0.75), line_width, Inches(0.015))
    bar.fill.solid()
    bar.fill.fore_color.rgb = RGBColor(*CARD_BORDER)
    bar.line.color.rgb = RGBColor(*CARD_BORDER)
    add_custom_textbox(slide, Inches(0.8), Inches(0.9), Inches(11.7), Inches(0.65), [
        [ {'text': title_text, 'font': 'Outfit', 'size': 24, 'bold': True, 'color': ACCENT_COLOR} ]
    ])
    if subtitle_text:
        add_custom_textbox(slide, Inches(0.8), Inches(1.5), Inches(11.7), Inches(0.3), [
            [ {'text': subtitle_text, 'font': 'Consolas', 'size': 10.5, 'bold': False, 'color': TEXT_MUTED} ]
        ])

# ----------------------------------------------------
# SLIDE 1: COVER (Split Layout with Clean Space)
# ----------------------------------------------------
slide1 = prs.slides.add_slide(prs.slide_layouts[6])
set_background(slide1)

add_custom_textbox(slide1, Inches(0.8), Inches(0.4), Inches(11.7), Inches(0.3), [
    [ {'text': "/ PROPUNERE DE PARTENERIAT STRATEGIC — CONFIDENȚIAL", 'font': 'Consolas', 'size': 10, 'bold': True, 'color': ACCENT_COLOR} ]
])

# Left column: Title & Lockup
add_custom_textbox(slide1, Inches(0.8), Inches(2.2), Inches(6.5), Inches(4.5), [
    [ {'text': "CHARGING THE EXPERIENCE", 'font': 'Outfit', 'size': 44, 'bold': True, 'color': ACCENT_COLOR, 'space_after': 15} ],
    [ {'text': "Stație de încărcare electrică premium @ The Fool Arena Nibiru", 'font': 'Arial', 'size': 18, 'bold': False, 'color': TEXT_MUTED, 'space_after': 40} ],
    [ {'text': "THE FOOL  ×  HEADLINE MANAGEMENT  ×  CADILLAC LYRIQ  ×  ", 'font': 'Consolas', 'size': 10, 'bold': True, 'color': ACCENT_COLOR},
      {"text": "[CHARGING PARTNER]", "font": "Consolas", "size": 10.5, "bold": True, "color": ACCENT_COLOR} ]
])

# Right column: Stylized Blueprint Box (representing EV Hub / Charger tech drawing)
add_card(slide1, Inches(8.0), Inches(1.8), Inches(4.5), Inches(4.5), CARD_BG, CARD_BORDER, border_width_pt=1.5)
add_custom_textbox(slide1, Inches(8.3), Inches(2.2), Inches(3.9), Inches(3.7), [
    [ {'text': "BLUEPRINT: PREMIUM EV STATION", 'font': 'Consolas', 'size': 11, 'bold': True, 'color': ACCENT_COLOR, 'space_after': 20, 'align': PP_ALIGN.CENTER} ],
    [ {'text': "• Caracteristici Tehnice Stație:\n  - Capacitate: 22 kW - 50 kW AC/DC\n  - Conector: Tip CCS Combo 2\n  - Design: Minimalist cu iluminare fină\n• Integrare CADILLAC Experience Hub:\n  - Amplasare adiacentă Lyriq\n  - Accesibilitate public VIP Nibiru", 'font': 'Arial', 'size': 10.5, 'color': ACCENT_COLOR, 'line_spacing': 1.45, 'space_after': 20} ],
    [ {'text': "[ SCHEMA SPEC: VER_1.2 ]", 'font': 'Consolas', 'size': 8, 'color': TEXT_MUTED, 'align': PP_ALIGN.CENTER} ]
])

# ----------------------------------------------------
# SLIDE 2: CONTEXT & LOCAȚIE
# ----------------------------------------------------
slide2 = prs.slides.add_slide(prs.slide_layouts[6])
set_background(slide2)
add_slide_header(slide2, "/ CONTEXT & LOCAȚIE", "De la mobilitate la entertainment premium", "CADILLAC EXPERIENCE HUB & PUBLIC NIBIRU")

divider2 = slide2.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.3), Inches(1.8), Inches(0.015), Inches(4.8))
divider2.fill.solid()
divider2.fill.fore_color.rgb = RGBColor(*CARD_BORDER)
divider2.line.color.rgb = RGBColor(*CARD_BORDER)

add_custom_textbox(slide2, Inches(0.8), Inches(1.9), Inches(5.0), Inches(4.5), [
    [ {'text': "Cadillac Lyriq va fi prezent în arenă, atrăgând un public matur, urban, cu putere mare de cumpărare. Stația completează natural acest ecosistem premium.", 'font': 'Arial', 'size': 13, 'bold': False, 'italic': True, 'color': ACCENT_COLOR, 'line_spacing': 1.3, 'space_after': 20} ],
    [ {'text': "PUNCTE CHEIE", 'font': 'Consolas', 'size': 12, 'bold': True, 'color': ACCENT_COLOR, 'space_after': 10} ],
    [ {'text': "• Cadillac Lyriq expus pe durata întregului sezon la Nibiru\n• Public matur 30+, cu apetit pentru lifestyle și tehnologie\n• Expunere excelentă și interacțiune directă cu audiența\n• Campanii dedicate și lead generation activ la fața locului", 'font': 'Arial', 'size': 11, 'bold': False, 'color': ACCENT_COLOR, 'line_spacing': 1.4} ]
])

# Right side: location map grid details card
add_card(slide2, Inches(6.8), Inches(2.2), Inches(5.7), Inches(3.8), CARD_BG, CARD_BORDER, border_width_pt=1)
add_custom_textbox(slide2, Inches(7.1), Inches(2.5), Inches(5.1), Inches(3.2), [
    [ {'text': "INTEGRAREA LOCAȚIEI [RADAR MAP]", 'font': 'Consolas', 'size': 11, 'bold': True, 'color': ACCENT_COLOR, 'space_after': 20} ],
    [ {'text': "• Node 01: THE FOOL ARENA (X:42.1 / Y:89.4)\n  - Punctul principal de divertisment și flux public\n• Node 02: CADILLAC HUB (X:74.3 / Y:23.5)\n  - Locația centrală de expunere Cadillac Lyriq\n• Node 03: STAȚIE EV TECH (X:89.2 / Y:44.1)\n  - Zona de demonstrație tehnologică a stației", 'font': 'Arial', 'size': 10.5, 'color': ACCENT_COLOR, 'line_spacing': 1.4, 'space_after': 20} ],
    [ {'text': "[ RADAR STATUS: ACTIVE / CAROIAJ: OK ]", 'font': 'Consolas', 'size': 8, 'color': TEXT_MUTED} ]
])
add_custom_textbox(slide2, Inches(6.8), Inches(6.2), Inches(5.7), Inches(0.3), [
    [ {'text': "SCHEMĂ INTEGRARE REȚEA LOCAȚIE", 'font': 'Consolas', 'size': 9.5, 'bold': True, 'color': ACCENT_COLOR, 'align': PP_ALIGN.CENTER} ]
])

# ----------------------------------------------------
# SLIDE 3: DE CE STAȚIA CONTEAZĂ
# ----------------------------------------------------
slide3 = prs.slides.add_slide(prs.slide_layouts[6])
set_background(slide3)

add_custom_textbox(slide3, Inches(0.8), Inches(0.4), Inches(11.7), Inches(0.3), [
    [ {'text': "/ DE CE STAȚIA CONTEAZĂ", 'font': 'Consolas', 'size': 10, 'bold': True, 'color': ACCENT_COLOR} ]
])

add_custom_textbox(slide3, Inches(0.8), Inches(1.8), Inches(6.0), Inches(4.8), [
    [ {'text': "Cea mai mare întrebare după „îmi place mașina” este „unde o încarc?”", 'font': 'Outfit', 'size': 30, 'bold': True, 'color': ACCENT_COLOR, 'space_after': 18} ],
    [ {'text': "Pentru mulți cumpărători de mașini electrice, infrastructura de încărcare este partea critică din ecuația deciziei de achiziție. Stația oferită de partener devine răspunsul vizibil, concret și integrat.", 'font': 'Arial', 'size': 12, 'bold': False, 'color': ACCENT_COLOR, 'line_spacing': 1.3, 'space_after': 22} ],
    [ {'text': "• Elimină anxietatea legată de autonomia EV la fața locului\n• Arată soluții practice concrete pentru acasă sau business\n• Transformă interesul teoretic în conversație comercială\n• Face experiența Cadillac mai practică, credibilă și completă", 'font': 'Arial', 'size': 11, 'bold': False, 'color': ACCENT_COLOR, 'line_spacing': 1.4} ]
])

# Right side: Visual stats details card
add_card(slide3, Inches(7.5), Inches(1.8), Inches(5.0), Inches(4.5), CARD_BG, CARD_BORDER, border_width_pt=1)
add_custom_textbox(slide3, Inches(7.8), Inches(2.2), Inches(4.4), Inches(3.7), [
    [ {'text': "FOCUS ACTIVARE TEHNOLOGICĂ", 'font': 'Consolas', 'size': 11, 'bold': True, 'color': ACCENT_COLOR, 'space_after': 20} ],
    [ {'text': "Infrastructura de încărcare premium rezolvă principala obiecție a publicului la achiziția unui vehicul electric. Partenerul devine pilonul tehnologic vizibil.", 'font': 'Arial', 'size': 11, 'color': ACCENT_COLOR, 'line_spacing': 1.4, 'space_after': 25} ],
    [ {'text': "SPECIFICAȚII TEHNICE EVALUATE:\n- Autonomie extinsă / Rapiditate încărcare (80% în 30 min)\n- Eficiență rezidențială (Smart Charger Home)\n- Siguranță și consultanță tehnică specializată", 'font': 'Arial', 'size': 10, 'color': ACCENT_COLOR, 'line_spacing': 1.3, 'space_after': 20} ],
    [ {'text': "[ EV CELL SCHEMA: CHARGING 80% / 400V / 32A ]", 'font': 'Consolas', 'size': 8, 'color': TEXT_MUTED} ]
])

# ----------------------------------------------------
# SLIDE 4: CONCEPTUL ACTIVĂRII
# ----------------------------------------------------
slide4 = prs.slides.add_slide(prs.slide_layouts[6])
set_background(slide4)
add_slide_header(slide4, "/ CONCEPTUL HUB-ULUI", "EV Experience Point", "CADILLAC LYRIQ + CHARGING PARTNER HUB")

divider4 = slide4.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.3), Inches(1.8), Inches(0.015), Inches(4.8))
divider4.fill.solid()
divider4.fill.fore_color.rgb = RGBColor(*CARD_BORDER)
divider4.line.color.rgb = RGBColor(*CARD_BORDER)

add_custom_textbox(slide4, Inches(0.8), Inches(1.9), Inches(5.0), Inches(4.5), [
    [ {'text': "O zonă exclusivă în cadrul The Fool Arena Nibiru unde publicul descoperă atât modelul Cadillac Lyriq, cât și soluția de încărcare recomandată.", 'font': 'Arial', 'size': 13, 'bold': False, 'italic': True, 'color': ACCENT_COLOR, 'line_spacing': 1.3, 'space_after': 18} ],
    [ {'text': "COMPONENTE HUB", 'font': 'Consolas', 'size': 12, 'bold': True, 'color': ACCENT_COLOR, 'space_after': 8} ],
    [ {'text': "• Cadillac Lyriq expus și stație de încărcare demo\n• Branding comun premium cu mecanism QR lead gen\n• Hostess / Brand Ambassador dedicat la fața locului\n• Materiale informative și photo corner interactiv\n• Integrare estetică de lux cu finisaje galbene", 'font': 'Arial', 'size': 10.5, 'bold': False, 'color': ACCENT_COLOR, 'line_spacing': 1.45} ]
])

# Right side blueprint box
add_card(slide4, Inches(6.8), Inches(2.2), Inches(5.7), Inches(3.8), CARD_BG, CARD_BORDER, border_width_pt=1)
add_custom_textbox(slide4, Inches(7.1), Inches(2.5), Inches(5.1), Inches(3.2), [
    [ {'text': "BLUEPRINT INTEGRARE ZONE [SCALE 1:50]", 'font': 'Consolas', 'size': 11, 'bold': True, 'color': ACCENT_COLOR, 'space_after': 15} ],
    [ {'text': "• Sector A-01: CADILLAC EXHIBIT ZONE (6.20m)\n  - Amplasament central Cadillac Lyriq pe platformă\n• Sector A-02: TECH CHARGING PORT (4.10m)\n  - Instalare stație tech de încărcare demo\n• Conexiune flux: Dotted line indică traseul vizitatorului", 'font': 'Arial', 'size': 10.5, 'color': ACCENT_COLOR, 'line_spacing': 1.4, 'space_after': 20} ],
    [ {'text': "[ SCHEMA REZ: CADILLAC_ZONE.DWG / APPROVED ]", 'font': 'Consolas', 'size': 8, 'color': TEXT_MUTED} ]
])
add_custom_textbox(slide4, Inches(6.8), Inches(6.2), Inches(5.7), Inches(0.3), [
    [ {'text': "CADILLAC EXPERIENCE HUB MAP BLUEPRINT", 'font': 'Consolas', 'size': 9.5, 'bold': True, 'color': ACCENT_COLOR, 'align': PP_ALIGN.CENTER} ]
])

# ----------------------------------------------------
# SLIDE 5: BENEFICIU PENTRU PARTENER (Grid of 3 Cards)
# ----------------------------------------------------
slide5 = prs.slides.add_slide(prs.slide_layouts[6])
set_background(slide5)
add_slide_header(slide5, "/ BENEFICII CHEIE", "Nu doar expunere. Demonstrație reală.", "BENEFICII TANGIBILE PENTRU PARTENERUL TEHNOLOGIC")

card_y = Inches(2.2)
card_w = Inches(3.64)
card_h = Inches(4.3)
gap = Inches(0.4)

benefits = [
    ("💡", "Asociere High-End", "Poziționarea stației ca soluția de încărcare oficială recomandată pentru legendarul brand american Cadillac și modelul său Lyriq."),
    ("🎯", "Generare de Lead-uri", "Contact direct cu proprietari de case sau administratori de business interesați de instalarea imediată a unei soluții de încărcare rezidențiale sau comerciale."),
    ("📸", "Conținut și PR", "Cadru vizual excelent pentru producția de materiale social media și campanii de PR, arătând produsul în mediul său nativ de lux.")
]
for idx, (icon, title, desc) in enumerate(benefits):
    card_x = Inches(0.8) + idx * (card_w + gap)
    add_card(slide5, card_x, card_y, card_w, card_h, CARD_BG, CARD_BORDER)
    add_custom_textbox(slide5, card_x + Inches(0.3), card_y + Inches(0.3), card_w - Inches(0.6), card_h - Inches(0.6), [
        [ {'text': icon, 'font': 'Arial', 'size': 24, 'space_after': 14} ],
        [ {'text': title.upper(), 'font': 'Outfit', 'size': 15, 'bold': True, 'color': ACCENT_COLOR, 'space_after': 10} ],
        [ {'text': desc, 'font': 'Arial', 'size': 10.5, 'bold': False, 'color': TEXT_MUTED, 'line_spacing': 1.3} ]
    ])

# ----------------------------------------------------
# SLIDE 6: LEAD GENERATION & COMERCIAL (Silver VIP Card)
# ----------------------------------------------------
slide6 = prs.slides.add_slide(prs.slide_layouts[6])
set_background(slide6)
add_slide_header(slide6, "/ LEAD GEN & ACTIVARE", "De la vizitator la potențial client", "FLUX DIGITAL & PACHET CLIENȚI CADILLAC")

divider6 = slide6.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.3), Inches(1.8), Inches(0.015), Inches(4.8))
divider6.fill.solid()
divider6.fill.fore_color.rgb = RGBColor(*CARD_BORDER)
divider6.line.color.rgb = RGBColor(*CARD_BORDER)

add_custom_textbox(slide6, Inches(0.8), Inches(1.9), Inches(5.0), Inches(4.5), [
    [ {'text': "Mecanism integrat prin QR code și o ofertă dedicată care să stimuleze conversia rapidă a vizitatorilor interesați.", 'font': 'Arial', 'size': 13, 'bold': False, 'italic': True, 'color': ACCENT_COLOR, 'line_spacing': 1.3, 'space_after': 18} ],
    [ {'text': "OFERTĂ EXCLUSIVĂ PROPUSĂ", 'font': 'Consolas', 'size': 12, 'bold': True, 'color': ACCENT_COLOR, 'space_after': 8} ],
    [ {'text': "• Audit de instalare gratuit la domiciliu pentru clienții Cadillac\n• Discount special de 15% pentru gama de stații inteligente\n• Instalare prioritară și servicii de consultanță EV la cheie\n• Colectare directă de lead-uri calificate prin scanare QR în arenă", 'font': 'Arial', 'size': 10.5, 'bold': False, 'color': ACCENT_COLOR, 'line_spacing': 1.45} ]
])

# Right side VIP card shape - Silver Metallic Color
card_x = Inches(7.5)
card_y = Inches(2.8)
card_w = Inches(4.3)
card_h = Inches(2.6)
add_card(slide6, card_x, card_y, card_w, card_h, VIP_CARD_BG, CARD_BORDER, border_width_pt=1.5)
add_custom_textbox(slide6, card_x + Inches(0.25), card_y + Inches(0.25), card_w - Inches(0.5), card_h - Inches(0.5), [
    [ {'text': "CADILLAC CLIENT VIP", 'font': 'Consolas', 'size': 9.5, 'bold': True, 'color': TEXT_MUTED, 'space_after': 15} ],
    [ {'text': "EV CHARGING PACK", 'font': 'Consolas', 'size': 13, 'bold': True, 'color': ACCENT_COLOR, 'space_after': 5} ],
    [ {'text': "Audit Gratuit + 15% Smart Charger Discount", 'font': 'Arial', 'size': 9.5, 'bold': False, 'color': TEXT_MUTED, 'space_after': 25} ],
    [ {'text': "RECOMANDAT CADILLAC LYRIQ", 'font': 'Consolas', 'size': 7.5, 'bold': True, 'color': TEXT_MUTED} ]
])

# ----------------------------------------------------
# SLIDE 7: CONȚINUT & COMUNICARE (Social Mockups Layout)
# ----------------------------------------------------
slide7 = prs.slides.add_slide(prs.slide_layouts[6])
set_background(slide7)
add_slide_header(slide7, "/ PROMOVARE & MEDIA", "Charging stories: EV explained by entertainers", "CAMPANIE DIGITALĂ ȘI FORMAT DE COMEDIE")

add_custom_textbox(slide7, Inches(0.8), Inches(1.9), Inches(4.6), Inches(4.5), [
    [ {'text': "Artiștii Headline transformă subiectul tehnic al încărcării electrice într-un conținut online ușor de înțeles, memorabil și viral.", 'font': 'Arial', 'size': 12.5, 'bold': False, 'italic': True, 'color': ACCENT_COLOR, 'line_spacing': 1.3, 'space_after': 18} ],
    [ {'text': "FORMATE DE CONȚINUT", 'font': 'Consolas', 'size': 12, 'bold': True, 'color': ACCENT_COLOR, 'space_after': 10} ],
    [ {'text': "• Reels & Stories cu Cadillac Lyriq la stație\n• „Cât durează încărcarea?” — scheci cu Dan Frânculescu\n• „Stația de acasă explicată simplu” — Nelu Cortea\n• „Unde o bagi în priză?” — mituri demontate de Bordea", 'font': 'Arial', 'size': 10.5, 'bold': False, 'color': ACCENT_COLOR, 'line_spacing': 1.5} ]
])

mockups = [
    ("@cortea", "The Fool Arena", "Când ești pe scenă dar mașina ta se încarcă singură la stație. Smart play!", "❤️ 4.2k   💬 182"),
    ("@thefool", "Nibiru Hub", "Cum arată soluția completă de mobilitate electrică în Cadillac Hub? Simplu: Design & Power.", "❤️ 5.8k   💬 245"),
    ("@danfranculescu", "The Fool Arena", "Explicăm încărcarea acasă fără să avem nevoie de cursuri de fizică. Doar tehnologie curată.", "❤️ 3.9k   💬 98")
]
card_w = Inches(2.25)
card_h = Inches(3.8)
gap = Inches(0.25)
for idx, (user, loc, text, footer) in enumerate(mockups):
    card_x = Inches(5.8) + idx * (card_w + gap)
    add_card(slide7, card_x, Inches(2.2), card_w, card_h, CARD_BG, CARD_BORDER)
    add_custom_textbox(slide7, card_x + Inches(0.15), Inches(2.4), card_w - Inches(0.3), card_h - Inches(0.5), [
        [ {'text': user, 'font': 'Outfit', 'size': 9.5, 'bold': True, 'color': ACCENT_COLOR} ],
        [ {'text': loc, 'font': 'Arial', 'size': 7.5, 'color': TEXT_MUTED, 'space_after': 12} ],
        [ {'text': f'"{text}"', 'font': 'Arial', 'size': 9, 'italic': True, 'color': TEXT_LIGHT, 'line_spacing': 1.25, 'space_after': 40} ],
        [ {'text': footer, 'font': 'Consolas', 'size': 8, 'bold': True, 'color': ACCENT_COLOR} ]
    ])

# ----------------------------------------------------
# SLIDE 8: PACHETE DE PARTENERIAT (3 Pricing Cards)
# ----------------------------------------------------
slide8 = prs.slides.add_slide(prs.slide_layouts[6])
set_background(slide8)
add_slide_header(slide8, "/ OPȚIUNI DE ASOCIERE", "Structură flexibilă de colaborare", "PACHETE DE COLABORARE ȘI VALORI DE INVESTIȚIE")

card_w = Inches(3.64)
card_h = Inches(4.3)
gap = Inches(0.4)

packages = [
    ("LEVEL 01", "Presence Partner", "• Stație de încărcare în Cadillac Hub\n• Branding fizic la locație\n• Sistem de colectare lead-uri QR\n• Mențiune în comunicarea generală", False),
    ("LEVEL 02", "Experience Partner", "• Tot ce include Presence Partner\n• Campanie dedicată Social Media\n• 1x format de conținut cu artiști\n• Branding digital pe paginile HLM", True),
    ("LEVEL 03", "Strategic Partner", "• Prezență completă & exclusivitate pe categorie\n• Campanie extinsă cu artiștii de top HLM\n• Eveniment exclusiv Private EV Night\n• Pachet comercial parteneriat Cadillac", False)
]
for idx, (lvl, name, features, highlight) in enumerate(packages):
    card_x = Inches(0.8) + idx * (card_w + gap)
    border_c = ACCENT_COLOR if highlight else CARD_BORDER
    border_w = 1.5 if highlight else 1.0
    add_card(slide8, card_x, Inches(2.2), card_w, card_h, CARD_BG, border_c, border_width_pt=border_w)
    
    add_custom_textbox(slide8, card_x + Inches(0.25), Inches(2.5), card_w - Inches(0.5), card_h - Inches(0.6), [
        [ {'text': lvl, 'font': 'Consolas', 'size': 9.5, 'bold': True, 'color': TEXT_MUTED, 'space_after': 5} ],
        [ {'text': name, 'font': 'Outfit', 'size': 16, 'bold': True, 'color': ACCENT_COLOR, 'space_after': 15} ],
        [ {'text': features, 'font': 'Arial', 'size': 10, 'color': ACCENT_COLOR, 'line_spacing': 1.4} ]
    ])

# ----------------------------------------------------
# SLIDE 9: NEXT STEP (Calendar & Contact Card)
# ----------------------------------------------------
slide9 = prs.slides.add_slide(prs.slide_layouts[6])
set_background(slide9)
add_slide_header(slide9, "/ PAȘI URMĂTORI", "Let’s charge the experience", "CONTACT ȘI CALENDAR DE IMPLEMENTARE")

calendar_steps = (
    "Pasul 01: Stabilirea configurației tehnice a stației din arenă\n\n"
    "Pasul 02: Validarea amplasamentului în Cadillac Experience Hub\n\n"
    "Pasul 03: Alegerea pachetului de parteneriat și beneficiilor conexe\n\n"
    "Pasul 04: Producția materialelor media și branding fizic\n\n"
    "Pasul 05: Lansarea oficială și demersurile de comunicare"
)
add_custom_textbox(slide9, Inches(0.8), Inches(1.9), Inches(6.0), Inches(0.4), [
    [ {'text': "CALENDAR IMPLEMENTARE", 'font': 'Consolas', 'size': 12, 'bold': True, 'color': ACCENT_COLOR} ]
])
add_custom_textbox(slide9, Inches(0.8), Inches(2.4), Inches(6.0), Inches(4.0), [
    [ {'text': calendar_steps, 'font': 'Arial', 'size': 10.5, 'color': ACCENT_COLOR} ]
])

# Right Panel Contact Card
panel_x = Inches(7.8)
panel_y = Inches(1.9)
panel_w = Inches(4.7)
panel_h = Inches(4.6)
add_card(slide9, panel_x, panel_y, panel_w, panel_h, CARD_BG, CARD_BORDER)

add_custom_textbox(slide9, panel_x + Inches(0.4), panel_y + Inches(0.4), panel_w - Inches(0.8), Inches(0.5), [
    [ {'text': "VĂ MULȚUMIM!", 'font': 'Outfit', 'size': 20, 'bold': True, 'color': ACCENT_COLOR} ]
])
bar_c9 = slide9.shapes.add_shape(MSO_SHAPE.RECTANGLE, panel_x + Inches(0.4), panel_y + Inches(0.9), panel_w - Inches(0.8), Inches(0.015))
bar_c9.fill.solid()
bar_c9.fill.fore_color.rgb = RGBColor(*ACCENT_COLOR)
bar_c9.line.color.rgb = RGBColor(*ACCENT_COLOR)

# Extract dynamic names from HTML parser if available, else use default
name1 = html_texts.get("name1", "CĂLIN CREȚU")
role1 = html_texts.get("role1", "CEO Headline Management")
email1 = html_texts.get("email1", "calin@headliners.ro")

name2 = html_texts.get("name2", "ELIZA RADU")
role2 = html_texts.get("role2", "Project Manager")
email2 = html_texts.get("email2", "eliza@headliners.ro")

contact_text = (
    f"{name1}\n{role1}\n{email1}\n\n"
    f"{name2}\n{role2}\n{email2}"
)
add_custom_textbox(slide9, panel_x + Inches(0.4), panel_y + Inches(1.15), panel_w - Inches(0.8), Inches(2.5), [
    [ {'text': contact_text, 'font': 'Outfit', 'size': 10.5, 'color': TEXT_WHITE, 'line_spacing': 1.2} ]
])

# Draw the Text logo instead of loading an image path
add_custom_textbox(slide9, panel_x + Inches(0.4), panel_y + Inches(3.9), panel_w - Inches(0.8), Inches(0.4), [
    [ {'text': "HEADLINE MANAGEMENT", 'font': 'Consolas', 'size': 10, 'bold': True, 'color': ACCENT_COLOR} ]
])

# ----------------------------------------------------
# SAVE PRESENTATION
# ----------------------------------------------------
prs.save(OUTPUT_PATH)
print(f"Prezentare PowerPoint salvată cu succes la:\n{OUTPUT_PATH}")
