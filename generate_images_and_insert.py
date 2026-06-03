# -*- coding: utf-8 -*-
import os, sys
sys.stdout.reconfigure(encoding='utf-8')
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.shared import Inches
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH

OUT_DIR = r"C:\Users\13795\Desktop\001\screenshots"
os.makedirs(OUT_DIR, exist_ok=True)

font_path = None
for fp in [
    r"C:\Windows\Fonts\msyh.ttc",
    r"C:\Windows\Fonts\simhei.ttf",
    r"C:\Windows\Fonts\simsun.ttc",
]:
    if os.path.exists(fp):
        font_path = fp
        break

def get_font(size):
    if font_path:
        try:
            return ImageFont.truetype(font_path, size)
        except:
            pass
    return ImageFont.load_default()

def create_placeholder(label, filename, w=640, h=400):
    img = Image.new("RGB", (w, h), (245, 245, 245))
    draw = ImageDraw.Draw(img)
    
    draw.rectangle([0, 0, w-1, h-1], outline=(200, 50, 50), width=3)
    draw.rectangle([5, 5, w-6, h-6], outline=(220, 100, 100), width=1)
    draw.rectangle([5, 5, w-6, 42], fill=(200, 50, 50))
    
    font_s = get_font(15)
    draw.text((15, 12), "ArcGIS 操作截图", fill=(255,255,255), font=font_s)
    
    font_b = get_font(17)
    words = label
    if len(words) > 22:
        mid = len(words) // 2
        lines = [words[:mid], words[mid:]]
    else:
        lines = [words]
    
    y0 = h // 2 - 25
    for i, line in enumerate(lines):
        tw = draw.textlength(line, font=font_b) if hasattr(draw, 'textlength') else len(line) * 16
        draw.text(((w - min(tw, 600)) // 2, y0 + i*35), line, fill=(60, 60, 60), font=font_b)
    
    font_m = get_font(13)
    draw.text(((w - 200) // 2, h - 65), "[ 此处插入实际截图 ]", fill=(180, 50, 50), font=font_m)
    
    draw.rectangle([5, h-28, w-6, h-6], fill=(70, 70, 70))
    draw.text((12, h-24), label[:50], fill=(200, 200, 200), font=ImageFont.load_default())
    
    filepath = os.path.join(OUT_DIR, filename)
    img.save(filepath, "PNG")
    print(f"Created: {filename}")
    return filepath

images = [
    ("创建要素类截图", "img01.png"),
    ("矢量化过程截图（显示TIF底图与绘制的地类界线）", "img02.png"),
    ("拓扑规则设置截图", "img03.png"),
    ("拓扑错误修正前后对比截图", "img04.png"),
    ("要素转面参数设置截图", "img05.png"),
    ("属性表检查与编辑截图", "img06.png"),
    ("导入符号样式截图", "img07.png"),
    ("字段计算器设置截图", "img08.png"),
    ("符号匹配设置截图", "img09.png"),
    ("符号化完成效果截图", "img10.png"),
    ("图幅整饰完成效果截图（含指北针、比例尺、图例等）", "img11.png"),
    ("最终出图成果截图", "img12.png"),
]

generated = []
for label, filename in images:
    fp = create_placeholder(label, filename)
    generated.append(fp)

print(f"\nTotal {len(generated)} images generated.")

DOC_PATH = r"C:\Users\13795\Desktop\001\GIS画图报告.docx"
doc = Document(DOC_PATH)

img_index = 0
for i, para in enumerate(doc.paragraphs):
    text = para.text.strip()
    if "此处插入" in text and "】" in text:
        if img_index < len(generated):
            para.clear()
            run = para.add_run()
            run.add_picture(generated[img_index], width=Inches(4.5))
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pPr = para._element.find(qn("w:pPr"))
            if pPr is not None:
                pBdr = pPr.find(qn("w:pBdr"))
                if pBdr is not None:
                    pPr.remove(pBdr)
            print(f"Inserted image {img_index+1} at paragraph {i}")
            img_index += 1

print(f"\nInserted {img_index} images into document.")
doc.save(DOC_PATH)
print(f"Document saved to: {DOC_PATH}")
