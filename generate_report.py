# -*- coding: utf-8 -*-
"""Generate GIS Report DOCX"""
import sys
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

doc = Document()
for section in doc.sections:
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.17)
    section.right_margin = Cm(3.17)

style = doc.styles['Normal']
style.font.name = 'SimSun'
style.font.size = Pt(12)
style._element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')
style.paragraph_format.line_spacing = 1.5
style.paragraph_format.space_after = Pt(6)

for i in range(1, 4):
    hs = doc.styles[f'Heading {i}']
    hs.font.name = 'SimHei'
    hs._element.rPr.rFonts.set(qn('w:eastAsia'), 'SimHei')
    hs.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)
    hs.font.bold = True

doc.styles['Heading 1'].font.size = Pt(18)
doc.styles['Heading 2'].font.size = Pt(14)
doc.styles['Heading 3'].font.size = Pt(12)

def ap(text, **kw):
    p = doc.add_paragraph()
    r = p.add_run(text)
    if kw.get('bold'): r.bold = True
    if kw.get('size'): r.font.size = Pt(kw['size'])
    if kw.get('fn'): r.font.name = kw['fn']
    if kw.get('align') is not None: p.alignment = kw['align']
    if kw.get('sb') is not None: p.paragraph_format.space_before = Pt(kw['sb'])
    if kw.get('sa') is not None: p.paragraph_format.space_after = Pt(kw['sa'])
    return p

def aipl(label):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    text = '【此处插入' + label + '】'
    r = p.add_run(text)
    r.font.size = Pt(11)
    r.font.color.rgb = RGBColor(0xFF, 0x00, 0x00)
    r.bold = True
    r.font.name = 'SimHei'
    r._element.rPr.rFonts.set(qn('w:eastAsia'), 'SimHei')
    pPr = p._element.get_or_add_pPr()
    pBdr = parse_xml('<w:pBdr %s><w:top w:val="single" w:sz="6" w:space="4" w:color="999999"/><w:left w:val="single" w:sz="6" w:space="4" w:color="999999"/><w:bottom w:val="single" w:sz="6" w:space="4" w:color="999999"/><w:right w:val="single" w:sz="6" w:space="4" w:color="999999"/></w:pBdr>' % nsdecls("w"))
    pPr.append(pBdr)

def atr(tbl, texts, bold=False):
    row = tbl.add_row()
    for i, txt in enumerate(texts):
        cell = row.cells[i]
        cell.text = ''
        p = cell.paragraphs[0]
        r = p.add_run(str(txt))
        r.font.size = Pt(11)
        if bold: r.bold = True

def add_bullet(text):
    p = doc.add_paragraph(text, style='List Bullet')
    for r in p.runs:
        r.font.size = Pt(12)

print("Functions ready, generating document...")
# ========== COVER PAGE ==========
for _ in range(6): ap('')
ap('地理信息系统（GIS）课程实践报告', bold=True, size=26, align=WD_ALIGN_PARAGRAPH.CENTER, fn='SimHei')
ap('')
ap('ArcGIS 矢量化制图全流程操作', bold=True, size=18, align=WD_ALIGN_PARAGRAPH.CENTER, fn='SimHei')
for _ in range(4): ap('')

tbl = doc.add_table(rows=4, cols=2)
tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
info = [['课程名称','地理信息系统（GIS）'],['实验题目','ArcGIS 矢量化制图'],['学生姓名','____________________'],['完成日期','____________________']]
for i,(k,v) in enumerate(info):
    for j,txt in enumerate([k,v]):
        cell = tbl.rows[i].cells[j]
        cell.text = ''
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(txt)
        r.font.size = Pt(14)
        if j==0: r.bold = True
for row in tbl.rows:
    row.cells[0].width = Cm(5)
    row.cells[1].width = Cm(8)
doc.add_page_break()
print("Cover done")

# ========== TOC ==========
doc.add_heading('目  录', level=1)
toc = [('一、实验概述',3),('二、数据准备与地理数据库建立',3),('三、地类要素矢量化',4),('四、拓扑检查与错误修正',5),('五、要素转面与属性编辑',6),('六、符号化配置',7),('七、图幅整饰与出图',8),('八、实验总结与心得',9)]
for t,p in toc: ap(f'{t}  ………………  {p}')
doc.add_page_break()
print("TOC done")

# ========== SECTION 1 ==========
doc.add_heading('一、实验概述', level=1)
doc.add_heading('1.1 实验目的', level=2)
ap('本次实验旨在通过ArcGIS软件完成一幅完整的土地利用矢量化制图，使学生掌握以下核心技能：')
add_bullet('地理数据库（GDB）的创建与管理；')
add_bullet('基于遥感影像（TIF）的地类要素矢量化操作；')
add_bullet('拓扑规则的建立与错误检查、修正；')
add_bullet('要素转面（Feature to Polygon）及属性传递；')
add_bullet('符号化配置与可视化表达；')
add_bullet('图幅整饰与出图输出。')

doc.add_heading('1.2 实验数据', level=2)
tbl = doc.add_table(rows=0, cols=2)
tbl.style = 'Light Grid Accent 1'
tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
tbl_data = [['数据类型','说明'],['TIF影像','遥感影像底图，作为矢量化参考'],['点要素（dlsx）','存储地类属性点，别名"地类属性"'],['线要素（dljx）','存储地类界线，别名"地类界线"'],['符号样式文件','用于配置地类符号的样式库']]
for i,(a,b) in enumerate(tbl_data): atr(tbl, [a,b], bold=(i==0))

doc.add_heading('1.3 实验软件', level=2)
ap('ArcGIS Desktop（ArcMap）')
print("Section 1 done")

# ========== SECTION 2 ==========
doc.add_heading('二、数据准备与地理数据库建立', level=1)
doc.add_heading('2.1 创建地理数据库（GDB）', level=2)
ap('打开 ArcCatalog 或 ArcMap 中的目录窗口，在指定工作路径下右键新建文件地理数据库（File Geodatabase），命名为主库（建议使用学号或项目名命名的GDB）。地理数据库是ArcGIS中存储空间数据和属性数据的核心容器，为后续所有要素类提供统一的存储环境。')

doc.add_heading('2.2 创建要素类', level=2)
ap('在已建立的GDB中，依次创建以下两个要素类：')
ap('（1）点要素 — dlsx（别名：地类属性）', bold=True)
ap('要素类型选择"点要素"，坐标系与TIF影像保持一致（建议使用与影像相同的投影坐标系），字段设计除默认的Shape字段外，增加一个"name"字段（文本型），用于记录地类属性编码。')
ap('（2）线要素 — dljx（别名：地类界线）', bold=True)
ap('要素类型选择"线要素"，坐标系与点要素保持一致，用于绘制各地类图斑之间的边界线。')
aipl('创建要素类截图')
print("Section 2 done")

# ========== SECTION 3 ==========
doc.add_heading('三、地类要素矢量化', level=1)
doc.add_heading('3.1 加载TIF影像底图', level=2)
ap('在ArcMap中加载TIF格式遥感影像作为矢量化底图。加载后可在影像属性中设置适当的显示拉伸方式（如标准差拉伸），以优化目视解译效果，提高矢量化精度。')

doc.add_heading('3.2 矢量化操作', level=2)
ap('激活编辑器（Editor）工具栏，开始编辑会话。基于TIF影像进行目视解译：')
add_bullet('对线要素dljx进行编辑：沿着影像中不同地类的边界，逐段绘制闭合或非闭合的界线，形成地类图斑的轮廓；')
add_bullet('对点要素dlsx进行编辑：在每个封闭地类图斑内部添加一个点要素，并在name字段中记录该图斑的地类编码；')
add_bullet('在绘制过程中，注意线要素的起始和结束位置应与实际地类边界吻合，避免产生不必要的悬挂点。')

doc.add_heading('3.3 图框复制与合并', level=2)
ap('将已有图框（Map Frame）或参考边界线要素复制到线图层dljx中，通过合并（Merge）操作将图框线与手动绘制的界线整合至同一线要素类中，确保后续要素转面时形成完整闭合的图斑边界。')
aipl('矢量化过程截图（显示TIF底图与绘制的地类界线）')
print("Section 3 done")

# ========== SECTION 4 ==========
doc.add_heading('四、拓扑检查与错误修正', level=1)
doc.add_heading('4.1 建立拓扑数据集', level=2)
ap('拓扑检查是确保矢量数据质量的关键步骤。操作流程如下：')
ap('步骤1：在原有GDB下新建要素数据集（Feature Dataset），命名为 TP；')
ap('步骤2：将点要素dlsx和线要素dljx复制到TP数据集中。注意：必须使用复制（Copy）而非直接移动，以保留原始数据；')
ap('步骤3：在TP数据集内部右键 → 新建 → 拓扑（Topology）；')
ap('步骤4：拓扑规则设定：仅设置一条核心规则——线要素dljx不能有悬挂点（Must Not Have Dangles）。该规则可确保所有线段的端点都能够与其他线段正确连接，避免出现未闭合的悬挂弧段。')
aipl('拓扑规则设置截图')

doc.add_heading('4.2 拓扑错误检查与修正', level=2)
ap('在ArcMap中加载拓扑并启动拓扑工具栏，使用"验证当前范围中的拓扑"功能检查拓扑错误。对于检测出的悬挂点错误，使用拓扑工具栏中的工具进行修正：')
add_bullet('修剪（Trim）：对于过长超出边界的短线进行修剪；')
add_bullet('延伸（Extend）：对于未完全连接到边界的线段进行延伸捕捉；')
add_bullet('捕捉（Snap）：将未闭合的端点精确捕捉到目标线段上。')
ap('反复进行"验证—修正—再验证"的迭代操作，直至拓扑错误清零。')
aipl('拓扑错误修正前后对比截图')
print("Section 4 done")

# ========== SECTION 5 ==========
doc.add_heading('五、要素转面与属性编辑', level=1)
doc.add_heading('5.1 要素转面（Feature to Polygon）', level=2)
ap('拓扑错误清零后，使用 ArcToolbox → 数据管理工具 → 要素 → 要素转面（Feature to Polygon）工具，将线要素dljx转换为面要素。在工具参数中，指定输入要素为dljx，将点要素dlsx设置为"属性标签"输入要素，这样dlsx中的属性字段（name字段及其地类编码）将自动传递给生成的面要素。')
aipl('要素转面参数设置截图')

doc.add_heading('5.2 属性检查与手动编辑', level=2)
ap('要素转面完成后，打开生成的面要素属性表，检查每个图斑的属性完整性：')
add_bullet('属性完整的面：已有从点要素继承的地类编码；')
add_bullet('属性为空的面：可能是在矢量化时遗漏了属性点标注的图斑，需要根据TIF影像目视辨别其地类，手工添加属性；')
add_bullet('对于属性为空的面，使用编辑器在属性表中手动输入对应的地类编码。')
aipl('属性表检查与编辑截图')
print("Section 5 done")

# ========== SECTION 6 ==========
doc.add_heading('六、符号化配置', level=1)
doc.add_heading('6.1 导入符号样式文件', level=2)
ap('符号化是制图可视化的重要环节。首先安装符号库中所需的字体文件（通常为.ttf格式），然后在ArcMap中添加符号样式文件（.style文件）：单击菜单栏"自定义"→"样式管理器"→"添加"，选择所需的符号样式库。')
aipl('导入符号样式截图')

doc.add_heading('6.2 新建地类名称字段', level=2)
ap('在面要素属性表中，新建一个文本型字段，命名为 dlmc（地类名称）。该字段用于存储地类的中文全称。')

doc.add_heading('6.3 字段计算与匹配', level=2)
ap('使用字段计算器（Field Calculator），将 dlsx 属性点中的 name 字段（地类编码）与预定义的地类名称映射表进行匹配，计算 dlmc 字段的值。具体方法：')
add_bullet('方法一：在字段计算器中使用Python字典进行编码转名称的映射转换；')
add_bullet('方法二：通过连接（Join）操作将编码表关联至面要素属性表。')
add_bullet('关键原则：dlmc 字段的值必须与符号样式文件中的名称完全一致，以确保后续符号匹配的准确性。')
aipl('字段计算器设置截图')

doc.add_heading('6.4 符号匹配', level=2)
ap('在面要素图层属性 → 符号系统选项卡中，选择"类别"→"与样式中的符号匹配"。将"值字段"设置为 dlmc，系统将自动根据 dlmc 的值与导入的样式库进行匹配，为不同地类赋予对应的符号样式。')
aipl('符号匹配设置截图')
ap('完成符号化后，各地类将以预定义的符号和颜色显示，形成清晰直观的土地利用专题图。')
aipl('符号化完成效果截图')
print("Section 6 done")

# ========== SECTION 7 ==========
doc.add_heading('七、图幅整饰与出图', level=1)
ap('地图经过符号化后，进入图幅整饰与输出阶段。完整的专题地图应包括以下图面要素：')

doc.add_heading('7.1 图面要素配置', level=2)
items = [
    ('图框','添加合适的图框样式，使地图具有完整的边界，体现正式感。'),
    ('指北针（North Arrow）','在图面左上角或右上角添加指北针，指示地图方向。'),
    ('比例尺（Scale Bar）','根据制图范围和输出纸张大小选择合适的比例尺样式，确保比例尺数值与实际制图比例一致。'),
    ('图例（Legend）','自动生成图例，显示各地类符号与名称的对应关系，对图例进行排版美化。'),
    ('标题','在图面上方居中添加地图标题，如"××地区土地利用现状图"。'),
    ('制图信息','在右下角添加制图单位、制图日期、数据来源、坐标系等元数据信息。'),
]
for title, desc in items:
    ap('', sb=6)
    p = doc.add_paragraph()
    r = p.add_run(f'{title}：')
    r.bold = True; r.font.size = Pt(12)
    r2 = p.add_run(desc); r2.font.size = Pt(12)

aipl('图幅整饰完成效果截图（含指北针、比例尺、图例等）')

doc.add_heading('7.2 导出与输出', level=2)
ap('在布局视图（Layout View）中调整各图面要素的位置和大小，确保整体美观协调。然后通过"文件"→"导出地图"功能，选择适当的输出格式：')
add_bullet('JPG/PNG：适用于汇报展示、插入文档等场景；')
add_bullet('PDF：适用于打印出版及成果归档；')
add_bullet('AI/EPS：适用于进一步矢量化排版编辑。')
aipl('最终出图成果截图')
print("Section 7 done")

# ========== SECTION 8 ==========
doc.add_heading('八、实验总结与心得', level=1)
ap('通过本次地理信息系统课程实践，我系统性地完成了基于ArcGIS平台的矢量化制图全流程操作。从最初的地理数据库搭建、要素类创建，到基于遥感影像的目视解译矢量化操作，再到拓扑检查与错误修正、要素转面与属性编辑、符号化配置，最后完成图幅整饰与出图，每个环节都让我对GIS的底层逻辑和操作规范有了更加深入的理解。')

ap('本次实验的关键收获与反思如下：', bold=True, size=12, sb=12)

doc.add_heading('8.1 拓扑检查的重要性', level=2)
ap('拓扑是GIS区别于一般绘图软件的核心特征之一。在矢量化过程中，线要素的连接质量直接决定了后续要素转面的成败。通过"不能有悬挂点"这条拓扑规则的运用和反复修正，我深刻体会到"数据质量是GIS分析的基石"这一原则。在实际工作中，拓扑检查应作为数据生产流程中不可逾越的质检环节。')

doc.add_heading('8.2 属性设计的严谨性', level=2)
ap('从点要素name字段的编码设计，到属性传递，再到dlmc字段的建立和符号匹配，这一属性流转链体现了GIS数据"空间+属性"双核心的思想。前期属性设计越规范，后期的符号化与分析操作越顺畅。地类编码与符号名称的一致性约束也让我认识到标准化数据字典在GIS项目中的基础性作用。')

doc.add_heading('8.3 符号化对地图表达的决定性影响', level=2)
ap('符号化不仅关乎美观，更关乎信息的有效传达。通过导入专业符号样式库并建立字段匹配规则，制图成果能够在视觉上清晰区分不同地类，使读者能够快速获取土地利用的空间分布信息。合理的色彩搭配和符号设计能大幅提升地图的可读性和专业性。')

doc.add_heading('8.4 存在的不足与改进方向', level=2)
ap('在矢量化过程中，部分地类边界在影像中不够清晰，导致界线绘制存在一定的主观判断误差，后续可尝试引入更高分辨率的遥感影像或多时相数据进行辅助判读。此外，在属性录入环节，建议进一步建立标准化编码体系，从源头减少属性录入错误。')

ap('')
ap('通过本次实验，我不仅掌握了ArcGIS的矢量化制图操作技能，更建立了GIS数据生产流程的系统性思维，为后续学习和实际应用奠定了坚实的基础。', size=12, sb=6)
print("Section 8 done")

# ========== SAVE ==========
out = r'C:\Users\13795\Desktop\001\GIS画图报告.docx'
doc.save(out)
print(f'\nReport saved to: {out}')
print('Done!')
