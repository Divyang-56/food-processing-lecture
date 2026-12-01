from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

prs = Presentation()
# Blank slide layout
blank_slide_layout = prs.slide_layouts[6]

def add_text(slide, text, left, top, width, height, font_size, bold=True, color=RGBColor(255, 255, 255)):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = 'Arial'
    return txBox

# ==========================================
# SLIDE 1: Title Slide
# ==========================================
slide1 = prs.slides.add_slide(blank_slide_layout)
bg = slide1.shapes.add_shape(1, 0, 0, Inches(10), Inches(7.5)) # Full Background
bg.fill.solid()
bg.fill.fore_color.rgb = RGBColor(45, 27, 14) # Dark Brown
bg.line.fill.background()

# Orange Accent Bar
bar = slide1.shapes.add_shape(1, Inches(1), Inches(3), Inches(0.1), Inches(2))
bar.fill.solid()
bar.fill.fore_color.rgb = RGBColor(192, 86, 33)
bar.line.fill.background()

add_text(slide1, "Present Status of Food\nProcessing Industries in India", Inches(1.5), Inches(2.8), Inches(7), Inches(1.5), 44, True)
add_text(slide1, "2026 & The Organizational Setup", Inches(1.5), Inches(4.5), Inches(7), Inches(0.5), 20, False, RGBColor(214, 158, 46))

# ==========================================
# SLIDE 2: Market Size & Footprint
# ==========================================
slide2 = prs.slides.add_slide(blank_slide_layout)
add_text(slide2, "Market Size & Economic Footprint", Inches(0.5), Inches(0.5), Inches(9), Inches(0.8), 32, True, RGBColor(45, 27, 14))

# Box 1 (Teal)
box1 = slide2.shapes.add_shape(1, Inches(1), Inches(2), Inches(2.5), Inches(3))
box1.fill.solid()
box1.fill.fore_color.rgb = RGBColor(35, 78, 82)
box1.line.fill.background()
add_text(slide2, "₹45.84L Cr", Inches(1), Inches(2.5), Inches(2.5), Inches(1), 36, True)
add_text(slide2, "Market Size", Inches(1), Inches(3.5), Inches(2.5), Inches(0.5), 16, False)

# Box 2 (Orange)
box2 = slide2.shapes.add_shape(1, Inches(3.75), Inches(2), Inches(2.5), Inches(3))
box2.fill.solid()
box2.fill.fore_color.rgb = RGBColor(221, 107, 32)
box2.line.fill.background()
add_text(slide2, "8.8%", Inches(3.75), Inches(2.5), Inches(2.5), Inches(1), 36, True)
add_text(slide2, "Manufacturing GVA", Inches(3.75), Inches(3.5), Inches(2.5), Inches(0.5), 16, False)

# Box 3 (Grey)
box3 = slide2.shapes.add_shape(1, Inches(6.5), Inches(2), Inches(2.5), Inches(3))
box3.fill.solid()
box3.fill.fore_color.rgb = RGBColor(45, 55, 72)
box3.line.fill.background()
add_text(slide2, "8.4%", Inches(6.5), Inches(2.5), Inches(2.5), Inches(1), 36, True)
add_text(slide2, "Agricultural GVA", Inches(6.5), Inches(3.5), Inches(2.5), Inches(0.5), 16, False)

# ==========================================
# SLIDE 3: Institutional Ecosystem
# ==========================================
slide3 = prs.slides.add_slide(blank_slide_layout)
add_text(slide3, "The Institutional Ecosystem", Inches(0.5), Inches(0.5), Inches(9), Inches(0.8), 32, True, RGBColor(45, 27, 14))

# MoFPI Box (Top)
mofpi = slide3.shapes.add_shape(1, Inches(3), Inches(1.5), Inches(4), Inches(1))
mofpi.fill.solid()
mofpi.fill.fore_color.rgb = RGBColor(43, 108, 176)
mofpi.line.fill.background()
add_text(slide3, "Ministry of Food Processing (MoFPI)", Inches(3), Inches(1.7), Inches(4), Inches(0.5), 18, True)

# Arrow (Down)
arrow = slide3.shapes.add_shape(2, Inches(4.8), Inches(2.5), Inches(0.4), Inches(0.8))
arrow.fill.solid()
arrow.fill.fore_color.rgb = RGBColor(160, 174, 192)

# 3 Sub-boxes
b1 = slide3.shapes.add_shape(1, Inches(0.5), Inches(3.5), Inches(2.8), Inches(1.5))
b1.fill.solid(); b1.fill.fore_color.rgb = RGBColor(237, 242, 247)
add_text(slide3, "Financial Agencies\n(IFCI & NABARD)", Inches(0.5), Inches(3.8), Inches(2.8), Inches(1), 16, True, RGBColor(0,0,0))

b2 = slide3.shapes.add_shape(1, Inches(3.6), Inches(3.5), Inches(2.8), Inches(1.5))
b2.fill.solid(); b2.fill.fore_color.rgb = RGBColor(237, 242, 247)
add_text(slide3, "Regulators\n(FSSAI, APEDA, MPEDA)", Inches(3.6), Inches(3.8), Inches(2.8), Inches(1), 16, True, RGBColor(0,0,0))

b3 = slide3.shapes.add_shape(1, Inches(6.7), Inches(3.5), Inches(2.8), Inches(1.5))
b3.fill.solid(); b3.fill.fore_color.rgb = RGBColor(237, 242, 247)
add_text(slide3, "Knowledge Partners\n(NIFTEM & IIFPT)", Inches(6.7), Inches(3.8), Inches(2.8), Inches(1), 16, True, RGBColor(0,0,0))

prs.save('Lecture_Presentation.pptx')
