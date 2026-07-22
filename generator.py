import os, json, requests, copy, shutil
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from lxml import etree
from datetime import datetime

with open('api_key.txt', 'r', encoding='utf-8') as f:
    api_key = f.read().strip()

TEMPLATES_DIR = 'templates'
os.makedirs(TEMPLATES_DIR, exist_ok=True)

# ========== ОТКЛЮЧЕНИЕ ОРФОГРАФИИ ==========
def disable_spellcheck(run):
    try:
        rPr = run._r.get_or_add_rPr()
        lang = etree.SubElement(rPr, qn('a:lang'))
        lang.set('val', 'en-US')
        lang.set('eastAsian', 'en-US')
    except: pass

def add_text(para, text, size=None, bold=False, color=None, align=None):
    run = para.add_run()
    run.text = text
    if size: run.font.size = size
    if bold: run.font.bold = bold
    if color: run.font.color.rgb = color
    disable_spellcheck(run)
    if align is not None: para.alignment = align
    return run

def set_para(para, text, size=None, bold=False, color=None, align=None):
    para.clear()
    return add_text(para, text, size, bold, color, align)

def add_textbox(slide, left, top, width, height):
    """Создаёт текстовое поле с фиксированной высотой (только ширина редактируемая)"""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    txBox.text_frame.word_wrap = True
    # Фиксируем высоту через XML
    try:
        xfrm = txBox._element.find('.//' + qn('a:xfrm'))
        if xfrm is not None:
            ext = xfrm.find(qn('a:ext'))
            if ext is not None:
                ext.set('cx', str(int(width)))
                ext.set('cy', str(int(height)))
    except: pass
    return txBox

# ========== БИБЛИОТЕКА ==========
def cleanup_old_files():
    files = [f for f in os.listdir('.') if f.startswith('presentation_') and f.endswith('.pptx')]
    if len(files) > 25:
        files.sort(key=lambda x: os.path.getmtime(x))
        for old in files[:-25]:
            try: os.remove(old)
            except: pass

def save_template(filepath, topic):
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe = "".join(c for c in topic[:30] if c.isalnum() or c in " _-").strip()
    shutil.copy(filepath, os.path.join(TEMPLATES_DIR, f"{timestamp}_{safe}.pptx"))

def get_template_text(filepath):
    try:
        prs = Presentation(filepath)
        return "\n".join([p.text for slide in prs.slides for shape in slide.shapes 
                         if shape.has_text_frame for p in shape.text_frame.paragraphs if p.text.strip()])
    except: return ""

# ========== ГЕНЕРАЦИЯ ТЕКСТА ==========
def generate_presentation(topic, fio, group, teacher, university, min_slides, style, example_file=None):
    sample_text = ""
    sample_path = "templates/sample_legal_text.txt"
    if os.path.exists(sample_path):
        with open(sample_path, "r", encoding="utf-8") as f:
            sample_text = f.read()
    
    if example_file and os.path.exists(example_file):
        save_template(example_file, topic)
    
    prompt = f"""ОБРАЗЕЦ КАЧЕСТВА:
---
{sample_text[:4000]}
---

Тема: "{topic}"
Стиль: {style}

ПРАВИЛА:
- Если тема касается статистики, цифр, показателей — обязательно приводи реальные данные со ссылками на источники (Росстат, официальные отчёты, сайты госорганов)
- Пример: "По данным Росстата за 2025 год, количество... (https://rosstat.gov.ru/...)"

ПРАВИЛА ТЕКСТА:
- Связный рассказ, без списков и буллитов
- Без обращений к читателю
- Без "Норма:", "Толкование:", "Пример:"
- НПА: Федеральный закон № 75-ФЗ "О..." от 22.01.2001
- {min_slides} слайдов, 4-8 предложений

Ответ — ТОЛЬКО JSON:
{{"slides": [{{"title": "Заголовок", "content": "Текст"}}, ...]}}"""
    
    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-3.1-flash-lite-preview:generateContent?key={api_key}"
    resp = requests.post(url, json={"contents": [{"parts": [{"text": prompt}]}], "generationConfig": {"temperature": 0.8, "maxOutputTokens": 8192}})
    text = resp.json()['candidates'][0]['content']['parts'][0]['text']
    
    if "`json" in text: text = text.split("`json")[1].split("`")[0]
    elif "`" in text: text = text.split("`")[1].split("`")[0]
    elif "{" in text: text = text[text.find("{"):text.rfind("}")+1]
    return json.loads(text.strip())["slides"]

# ========== ТЕМА: РАЗГОВОРНЫЙ ==========
def apply_simple_theme(prs, topic, fio, group, teacher, university, slides_data, image_path=None):
    W, H = prs.slide_width, prs.slide_height
    green = RGBColor(0, 150, 100)
    light_bg = RGBColor(245, 255, 250)
    dark_text = RGBColor(50, 50, 50)
    gray = RGBColor(220, 220, 220)
    
    # ТИТУЛЬНЫЙ (без фото)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, H)
    bg.fill.solid(); bg.fill.fore_color.rgb = RGBColor(255,255,255); bg.line.fill.background()
    
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.5), H)
    bar.fill.solid(); bar.fill.fore_color.rgb = green; bar.line.fill.background()
    
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.3), Inches(1), Inches(11), Inches(5.5))
    card.fill.solid(); card.fill.fore_color.rgb = RGBColor(255,255,255)
    card.line.color.rgb = gray; card.line.width = Pt(1)
    
    txBox = add_textbox(slide, Inches(2), Inches(1.5), Inches(9.5), Inches(0.6))
    set_para(txBox.text_frame.paragraphs[0], university, Pt(16), color=RGBColor(100,100,100), align=PP_ALIGN.CENTER)
    
    txBox = add_textbox(slide, Inches(2), Inches(2.8), Inches(9.5), Inches(1.5))
    tf = txBox.text_frame; tf.word_wrap = True
    set_para(tf.paragraphs[0], topic, Pt(34), bold=True, color=green, align=PP_ALIGN.CENTER)
    
    txBox = add_textbox(slide, Inches(2), Inches(6.3), Inches(9.5), Inches(0.4))
    set_para(txBox.text_frame.paragraphs[0], f"Выполнил: {fio}  |  Группа: {group}  |  Преподаватель: {teacher}", 
             Pt(12), color=RGBColor(150,150,150), align=PP_ALIGN.CENTER)
    
    # СЛАЙДЫ С КОНТЕНТОМ (с фото справа)
    for idx, sd in enumerate(slides_data):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, H)
        bg.fill.solid(); bg.fill.fore_color.rgb = light_bg; bg.line.fill.background()
        
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.5), H)
        bar.fill.solid(); bar.fill.fore_color.rgb = green; bar.line.fill.background()
        
        # Карточка
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(0.3), Inches(11.833), Inches(6.8))
        card.fill.solid(); card.fill.fore_color.rgb = RGBColor(255,255,255)
        card.line.color.rgb = gray; card.line.width = Pt(1)
        
        # Заголовок
        txBox = add_textbox(slide, Inches(1.5), Inches(0.5), Inches(8), Inches(0.7))
        set_para(txBox.text_frame.paragraphs[0], sd["title"], Pt(26), bold=True, color=green)
        
        # Линия
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.5), Inches(1.3), Inches(8), Inches(0.02))
        line.fill.solid(); line.fill.fore_color.rgb = green; line.line.fill.background()
        
        # Текст слева
        txBox = add_textbox(slide, Inches(1.5), Inches(1.5), Inches(8), Inches(5.3))
        tf = txBox.text_frame; tf.word_wrap = True
        text_len = len(sd["content"])
        fs = Pt(20) if text_len < 250 else Pt(18) if text_len < 400 else Pt(16)
        set_para(tf.paragraphs[0], sd["content"], fs, color=dark_text)
        tf.paragraphs[0].line_spacing = Pt(28) if text_len < 250 else Pt(24)
        
        # Фото-плейсхолдер справа
        photo = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(10), Inches(1.5), Inches(2.5), Inches(2.5))
        photo.fill.solid(); photo.fill.fore_color.rgb = RGBColor(240,240,240)
        photo.line.color.rgb = RGBColor(200,200,200); photo.line.width = Pt(1)
        tf = photo.text_frame; tf.word_wrap = True
        set_para(tf.paragraphs[0], "МЕСТО\nДЛЯ\nФОТО", Pt(11), color=RGBColor(180,180,180), align=PP_ALIGN.CENTER)
        
        if image_path and os.path.exists(image_path):
            try:
                old_pic = photo._element
                old_pic.getparent().remove(old_pic)
                slide.shapes.add_picture(image_path, Inches(10), Inches(1.5), Inches(2.5), Inches(2.5))
            except: pass
        
        # Номер
        num = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(12.2), Inches(6.8), Inches(0.5), Inches(0.4))
        num.fill.solid(); num.fill.fore_color.rgb = green; num.line.fill.background()
        set_para(num.text_frame.paragraphs[0], str(idx+2), Pt(9), color=RGBColor(255,255,255), align=PP_ALIGN.CENTER)
    
    # ФИНАЛЬНЫЙ
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, H)
    bg.fill.solid(); bg.fill.fore_color.rgb = RGBColor(255,255,255); bg.line.fill.background()
    
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.5), H)
    bar.fill.solid(); bar.fill.fore_color.rgb = green; bar.line.fill.background()
    
    txBox = add_textbox(slide, Inches(2), Inches(2.8), Inches(9.5), Inches(1.5))
    tf = txBox.text_frame; tf.word_wrap = True
    set_para(tf.paragraphs[0], "Спасибо за внимание!", Pt(44), bold=True, color=green, align=PP_ALIGN.CENTER)
    
    # Фото на финальном
    if image_path and os.path.exists(image_path):
        slide.shapes.add_picture(image_path, Inches(5), Inches(4.2), Inches(3.5), Inches(2.5))

# ========== ТЕМА: ЮРИДИЧЕСКИЙ ==========
def apply_legal_theme(prs, topic, fio, group, teacher, university, slides_data, image_path=None):
    W, H = prs.slide_width, prs.slide_height
    navy = RGBColor(0, 40, 80)
    gold = RGBColor(200, 170, 50)
    white = RGBColor(255, 255, 255)
    dark_text = RGBColor(30, 30, 30)
    cream = RGBColor(250, 250, 245)
    
    # ТИТУЛЬНЫЙ (без фото)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, H)
    bg.fill.solid(); bg.fill.fore_color.rgb = navy; bg.line.fill.background()
    
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(3.3), W, Inches(0.04))
    bar.fill.solid(); bar.fill.fore_color.rgb = gold; bar.line.fill.background()
    
    txBox = add_textbox(slide, Inches(2), Inches(1), Inches(9.5), Inches(0.6))
    set_para(txBox.text_frame.paragraphs[0], university, Pt(16), color=gold, align=PP_ALIGN.CENTER)
    
    txBox = add_textbox(slide, Inches(1.5), Inches(3.6), Inches(10.5), Inches(1.5))
    tf = txBox.text_frame; tf.word_wrap = True
    set_para(tf.paragraphs[0], topic, Pt(36), bold=True, color=white, align=PP_ALIGN.CENTER)
    
    txBox = add_textbox(slide, Inches(2), Inches(6.8), Inches(9.5), Inches(0.4))
    set_para(txBox.text_frame.paragraphs[0], f"Выполнил: {fio}  |  Группа: {group}  |  Преподаватель: {teacher}", 
             Pt(12), color=gold, align=PP_ALIGN.CENTER)
    
    # СЛАЙДЫ С КОНТЕНТОМ (с фото справа)
    for idx, sd in enumerate(slides_data):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, H)
        bg.fill.solid(); bg.fill.fore_color.rgb = cream; bg.line.fill.background()
        
        # Верхняя плашка
        header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, Inches(1))
        header.fill.solid(); header.fill.fore_color.rgb = navy; header.line.fill.background()
        
        txBox = add_textbox(slide, Inches(0.8), Inches(0.15), Inches(8.5), Inches(0.7))
        set_para(txBox.text_frame.paragraphs[0], sd["title"], Pt(28), bold=True, color=white)
        
        # Карточка с золотой рамкой
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), Inches(1.3), Inches(12.333), Inches(5.8))
        card.fill.solid(); card.fill.fore_color.rgb = white
        card.line.color.rgb = gold; card.line.width = Pt(1.5)
        
        # Текст слева
        txBox = add_textbox(slide, Inches(1), Inches(1.6), Inches(8.5), Inches(5.2))
        tf = txBox.text_frame; tf.word_wrap = True
        text_len = len(sd["content"])
        fs = Pt(20) if text_len < 250 else Pt(18) if text_len < 400 else Pt(16)
        set_para(tf.paragraphs[0], sd["content"], fs, color=dark_text)
        tf.paragraphs[0].line_spacing = Pt(28) if text_len < 250 else Pt(24)
        
        # Фото-плейсхолдер справа
        photo = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(9.5), Inches(1.6), Inches(3), Inches(3))
        photo.fill.solid(); photo.fill.fore_color.rgb = RGBColor(240,240,240)
        photo.line.color.rgb = gold; photo.line.width = Pt(1)
        tf = photo.text_frame; tf.word_wrap = True
        set_para(tf.paragraphs[0], "МЕСТО\nДЛЯ\nФОТО", Pt(11), color=gold, align=PP_ALIGN.CENTER)
        
        if image_path and os.path.exists(image_path):
            try:
                old_pic = photo._element
                old_pic.getparent().remove(old_pic)
                slide.shapes.add_picture(image_path, Inches(9.5), Inches(1.6), Inches(3), Inches(3))
            except: pass
        
        # Номер
        num = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(12.2), Inches(6.8), Inches(0.5), Inches(0.4))
        num.fill.solid(); num.fill.fore_color.rgb = navy; num.line.fill.background()
        set_para(num.text_frame.paragraphs[0], str(idx+2), Pt(9), color=white, align=PP_ALIGN.CENTER)
    
    # ФИНАЛЬНЫЙ
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, H)
    bg.fill.solid(); bg.fill.fore_color.rgb = navy; bg.line.fill.background()
    
    txBox = add_textbox(slide, Inches(2), Inches(2.8), Inches(9.5), Inches(1.5))
    tf = txBox.text_frame; tf.word_wrap = True
    set_para(tf.paragraphs[0], "Спасибо за внимание!", Pt(44), bold=True, color=white, align=PP_ALIGN.CENTER)
    
    if image_path and os.path.exists(image_path):
        slide.shapes.add_picture(image_path, Inches(5), Inches(4.2), Inches(3.5), Inches(2.5))

# ========== ОСТАЛЬНЫЕ ПРЕСЕТЫ ==========
PRESETS = {
    "Scientific": {"bg": RGBColor(128,0,0), "text": RGBColor(50,30,15), "header": RGBColor(128,0,0), "accent": RGBColor(220,180,140), "slide": RGBColor(255,250,240)},
    "Unique": {"bg": RGBColor(30,50,80), "text": RGBColor(40,40,40), "header": RGBColor(60,100,200), "accent": RGBColor(0,180,200), "slide": RGBColor(240,245,255)},
}

def apply_preset(prs, style, C, topic, fio, group, teacher, university, slides_data, image_path=None):
    """Универсальная тема с фото-плейсхолдером"""
    W, H = prs.slide_width, prs.slide_height
    
    # ТИТУЛЬНЫЙ
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid(); slide.background.fill.fore_color.rgb = C["bg"]
    
    txBox = add_textbox(slide, Inches(2), Inches(1.2), Inches(9.333), Inches(0.6))
    set_para(txBox.text_frame.paragraphs[0], university, Pt(18), color=C["accent"], align=PP_ALIGN.CENTER)
    
    txBox = add_textbox(slide, Inches(1.5), Inches(3.5), Inches(10.333), Inches(1.5))
    tf = txBox.text_frame; tf.word_wrap = True
    set_para(tf.paragraphs[0], topic, Pt(36), bold=True, color=RGBColor(255,255,255) if style != "Scientific" else C["header"], align=PP_ALIGN.CENTER)
    
    txBox = add_textbox(slide, Inches(2), Inches(5.8), Inches(9.333), Inches(0.6))
    set_para(txBox.text_frame.paragraphs[0], f"Выполнил: {fio}  |  Группа: {group}  |  Преподаватель: {teacher}", 
             Pt(14), color=C["accent"], align=PP_ALIGN.CENTER)
    
    # СЛАЙДЫ С ФОТО
    for idx, sd in enumerate(slides_data):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, H)
        bg.fill.solid(); bg.fill.fore_color.rgb = C["slide"]; bg.line.fill.background()
        
        header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, Inches(1.1))
        header.fill.solid(); header.fill.fore_color.rgb = C["header"]; header.line.fill.background()
        
        txBox = add_textbox(slide, Inches(1), Inches(0.15), Inches(8.5), Inches(0.85))
        set_para(txBox.text_frame.paragraphs[0], sd["title"], Pt(28), bold=True, color=RGBColor(255,255,255))
        
        # Текст слева
        text_len = len(sd["content"])
        fs = Pt(20) if text_len < 250 else Pt(18) if text_len < 400 else Pt(16)
        ls = Pt(28) if text_len < 250 else Pt(24)
        
        txBox = add_textbox(slide, Inches(1.2), Inches(1.4), Inches(8.5), Inches(5.5))
        tf = txBox.text_frame; tf.word_wrap = True
        set_para(tf.paragraphs[0], sd["content"], fs, color=C["text"])
        tf.paragraphs[0].line_spacing = ls
        
        # Фото-плейсхолдер справа
        photo = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(10), Inches(1.5), Inches(2.8), Inches(2.8))
        photo.fill.solid(); photo.fill.fore_color.rgb = RGBColor(240,240,240)
        photo.line.color.rgb = C["accent"]; photo.line.width = Pt(1)
        tf = photo.text_frame; tf.word_wrap = True
        set_para(tf.paragraphs[0], "МЕСТО\nДЛЯ\nФОТО", Pt(11), color=C["accent"], align=PP_ALIGN.CENTER)
        
        if image_path and os.path.exists(image_path):
            try:
                old = photo._element; old.getparent().remove(old)
                slide.shapes.add_picture(image_path, Inches(10), Inches(1.5), Inches(2.8), Inches(2.8))
            except: pass
        
        num = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(12.2), Inches(6.8), Inches(0.5), Inches(0.4))
        num.fill.solid(); num.fill.fore_color.rgb = C["accent"]; num.line.fill.background()
        set_para(num.text_frame.paragraphs[0], str(idx+2), Pt(9), color=RGBColor(255,255,255), align=PP_ALIGN.CENTER)
    
    # ФИНАЛЬНЫЙ
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid(); slide.background.fill.fore_color.rgb = C["bg"]
    
    txBox = add_textbox(slide, Inches(2), Inches(2.8), Inches(9.333), Inches(1.5))
    tf = txBox.text_frame; tf.word_wrap = True
    set_para(tf.paragraphs[0], "Спасибо за внимание!", Pt(44), bold=True, color=RGBColor(255,255,255) if style != "Scientific" else C["header"], align=PP_ALIGN.CENTER)
    
    if image_path and os.path.exists(image_path):
        slide.shapes.add_picture(image_path, Inches(5.2), Inches(4.2), Inches(3), Inches(2.5))
    W, H = prs.slide_width, prs.slide_height
    
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid(); slide.background.fill.fore_color.rgb = C["bg"]
    
    txBox = add_textbox(slide, Inches(2), Inches(1.2), Inches(9.333), Inches(0.6))
    set_para(txBox.text_frame.paragraphs[0], university, Pt(18), color=C["accent"], align=PP_ALIGN.CENTER)
    
    txBox = add_textbox(slide, Inches(1.5), Inches(3.5), Inches(10.333), Inches(1.5))
    tf = txBox.text_frame; tf.word_wrap = True
    set_para(tf.paragraphs[0], topic, Pt(36), bold=True, color=RGBColor(255,255,255) if style != "Scientific" else C["header"], align=PP_ALIGN.CENTER)
    
    txBox = add_textbox(slide, Inches(2), Inches(5.8), Inches(9.333), Inches(0.6))
    set_para(txBox.text_frame.paragraphs[0], f"Выполнил: {fio}  |  Группа: {group}  |  Преподаватель: {teacher}", 
             Pt(14), color=C["accent"], align=PP_ALIGN.CENTER)
    
    for idx, sd in enumerate(slides_data):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, H)
        bg.fill.solid(); bg.fill.fore_color.rgb = C["slide"]; bg.line.fill.background()
        
        header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, Inches(1.1))
        header.fill.solid(); header.fill.fore_color.rgb = C["header"]; header.line.fill.background()
        
        txBox = add_textbox(slide, Inches(1), Inches(0.15), Inches(11.333), Inches(0.85))
        set_para(txBox.text_frame.paragraphs[0], sd["title"], Pt(28), bold=True, color=RGBColor(255,255,255))
        
        text_len = len(sd["content"])
        fs = Pt(22) if text_len < 200 else Pt(20) if text_len < 350 else Pt(18)
        ls = Pt(34) if text_len < 200 else Pt(30) if text_len < 350 else Pt(26)
        
        txBox = add_textbox(slide, Inches(1.2), Inches(1.4), Inches(11), Inches(5.5))
        tf = txBox.text_frame; tf.word_wrap = True
        set_para(tf.paragraphs[0], sd["content"], fs, color=C["text"])
        tf.paragraphs[0].line_spacing = ls
        
        num = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(12), Inches(6.7), Inches(0.7), Inches(0.5))
        num.fill.solid(); num.fill.fore_color.rgb = C["accent"]; num.line.fill.background()
        set_para(num.text_frame.paragraphs[0], str(idx+2), Pt(10), color=RGBColor(255,255,255), align=PP_ALIGN.CENTER)
    
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid(); slide.background.fill.fore_color.rgb = C["bg"]
    
    txBox = add_textbox(slide, Inches(2), Inches(2.8), Inches(9.333), Inches(1.5))
    tf = txBox.text_frame; tf.word_wrap = True
    set_para(tf.paragraphs[0], "Спасибо за внимание!", Pt(44), bold=True, color=RGBColor(255,255,255), align=PP_ALIGN.CENTER)
    
    if image_path and os.path.exists(image_path):
        slide.shapes.add_picture(image_path, Inches(5.2), Inches(4.2), Inches(3), Inches(2.5))

# ========== "ПО ОБРАЗЦУ" ==========
def clear_all_text(slide):
    for shape in slide.shapes:
        if shape.has_text_frame:
            for p in shape.text_frame.paragraphs: p.clear()

def insert_title_text(slide, topic, university, fio, group, teacher):
    fields = [university, topic, f"Выполнил: {fio}  |  Группа: {group}  |  Преподаватель: {teacher}"]
    fi = 0
    for shape in slide.shapes:
        if shape.has_text_frame and fi < len(fields):
            for p in shape.text_frame.paragraphs:
                if fi < len(fields):
                    set_para(p, fields[fi]); fi += 1

def insert_content_text(slide, title, content):
    parts = [title, content]; pi = 0
    for shape in slide.shapes:
        if shape.has_text_frame and pi < len(parts):
            for p in shape.text_frame.paragraphs:
                if pi < len(parts):
                    set_para(p, parts[pi]); pi += 1

def insert_final_text(slide):
    for shape in slide.shapes:
        if shape.has_text_frame:
            for p in shape.text_frame.paragraphs:
                set_para(p, "Спасибо за внимание!"); return

def duplicate_slide(prs, source_slide):
    new_slide = prs.slides.add_slide(source_slide.slide_layout)
    for shape in list(new_slide.shapes):
        shape._element.getparent().remove(shape._element)
    for shape in source_slide.shapes:
        new_slide.shapes._spTree.append(copy.deepcopy(shape._element))
    return new_slide

def replace_text_in_file(source_path, output_path, topic, fio, group, teacher, university, slides_content, image_path=None):
    shutil.copy(source_path, output_path)
    prs = Presentation(output_path)
    slides = list(prs.slides)
    if len(slides) == 0: return
    
    clear_all_text(slides[0]); insert_title_text(slides[0], topic, university, fio, group, teacher)
    template = slides[1] if len(slides) > 1 else slides[0]
    
    while len(prs.slides) > 1:
        rId = prs.slides._sldIdLst[-1].get(qn('r:id'))
        if rId: prs.part.drop_rel(rId)
        prs.slides._sldIdLst.remove(prs.slides._sldIdLst[-1])
    
    for sd in slides_content:
        new_slide = duplicate_slide(prs, template)
        clear_all_text(new_slide); insert_content_text(new_slide, sd["title"], sd["content"])
    
    final_slide = duplicate_slide(prs, slides[-1] if len(slides) > 2 else slides[0])
    clear_all_text(final_slide); insert_final_text(final_slide)
    
    if image_path and os.path.exists(image_path):
        try: final_slide.shapes.add_picture(image_path, Inches(5.2), Inches(4.2), Inches(3), Inches(2.5))
        except: pass
    prs.save(output_path)

# ========== ГЛАВНАЯ ==========
def create_pptx(topic, fio, group, teacher, university, slides_data, style, image_path=None, example_file=None):
    cleanup_old_files()
    
    if style == "By" and example_file and os.path.exists(example_file):
        output = f"presentation_{abs(hash(topic)) % 10000}.pptx"
        replace_text_in_file(example_file, output, topic, fio, group, teacher, university, slides_data, image_path)
        return output
    
    prs = Presentation()
    prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    
    if style == "Simple":
        apply_simple_theme(prs, topic, fio, group, teacher, university, slides_data, image_path)
    elif style == "Legal":
        apply_legal_theme(prs, topic, fio, group, teacher, university, slides_data, image_path)
    else:
        C = PRESETS.get(style, PRESETS["Unique"])
        apply_preset(prs, style, C, topic, fio, group, teacher, university, slides_data, image_path)
    
    filename = f"presentation_{abs(hash(topic)) % 10000}.pptx"
    prs.save(filename); return filename
