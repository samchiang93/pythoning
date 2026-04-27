"""
创建测试用的Word文档，包含各种格式错误
"""
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

def create_test_document():
    doc = Document()

    # 1. 标题（格式错误：用了宋体，字号不对）
    title = doc.add_heading('关于2024年度工作总结的报告', level=0)
    title.runs[0].font.name = '宋体'
    title.runs[0].font.size = Pt(18)  # 应该是二号=22磅
    title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

    # 2. 主送机关（格式错误：字体不对）
    p = doc.add_paragraph()
    run = p.add_run('各部门、各下属单位：')
    run.font.name = '微软雅黑'
    run.font.size = Pt(16)

    # 3. 正文（格式错误：行间距不对，没有首行缩进）
    p = doc.add_paragraph()
    run = p.add_run('2024年是公司发展的关键一年，全体员工共同努力，圆满完成了各项工作任务。现将全年工作总结如下：')
    run.font.name = '宋体'
    run.font.size = Pt(14)  # 应该是三号=16磅
    p.paragraph_format.line_spacing = Pt(20)  # 应该是29.6磅
    p.paragraph_format.first_line_indent = Cm(0)  # 应该是0.74cm

    # 4. 一级标题（编号正确：一、）
    p = doc.add_paragraph('一、工作开展情况', style='Heading 1')
    p.runs[0].font.name = '宋体'  # 应该是黑体
    p.runs[0].font.size = Pt(16)

    # 二级标题（编号正确：(一)）
    p = doc.add_paragraph('(一)主要成绩', style='Heading 2')
    p.runs[0].font.name = '宋体'  # 应该是楷体_GB2312

    # 正文
    p = doc.add_paragraph('全年实现营业收入12亿元，同比增长15%，超额完成年度目标任务。市场份额进一步扩大，品牌影响力显著提升。')
    p.paragraph_format.line_spacing = Pt(24)

    # 三级标题（编号正确：1.）
    p = doc.add_paragraph('1.业务发展', style='Heading 3')
    p.runs[0].font.name = '黑体'  # 应该是仿宋_GB2312

    # 正文
    p = doc.add_paragraph('核心业务保持快速增长，新业务板块实现突破，产品线进一步完善。')

    # 三级标题（编号跳号：应该是2.，这里写成3.）
    p = doc.add_paragraph('3.内部管理', style='Heading 3')
    p.runs[0].font.name = '黑体'

    # 正文
    p = doc.add_paragraph('管理制度进一步完善，流程优化取得显著成效，运营效率提升20%。')

    # 二级标题（编号正确：(二)）
    p = doc.add_paragraph('(二)存在的问题', style='Heading 2')
    p.runs[0].font.name = '宋体'

    # 正文
    p = doc.add_paragraph('在看到成绩的同时，我们也清醒地认识到工作中还存在一些不足和问题。')

    # 一级标题（编号跳号：应该是二、，这里写成三、）
    p = doc.add_paragraph('三、2025年工作计划', style='Heading 1')
    p.runs[0].font.name = '宋体'

    # 二级标题（编号重号：应该是(一)，这里写成(一)没问题？不，应该是新的一级标题下的(一)，是对的）
    p = doc.add_paragraph('(一)总体目标', style='Heading 2')
    p.runs[0].font.name = '宋体'

    # 三级标题（编号格式错误：应该是1.，这里写成(1)）
    p = doc.add_paragraph('(1)营业收入目标', style='Heading 3')

    # 正文
    p = doc.add_paragraph('2025年计划实现营业收入15亿元，同比增长25%。')

    # 附件（格式错误：没有左空二字）
    p = doc.add_paragraph('附件：2024年度主要指标完成情况表')
    p.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT

    # 成文日期（格式错误：没有右空4字，用了中文数字）
    p = doc.add_paragraph('二〇二四年十二月三十一日')
    p.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER  # 应该是右对齐

    # 保存文档
    doc.save('测试文档_有错误.docx')
    print("测试文档创建成功：测试文档_有错误.docx")
    print("文档包含以下错误：")
    print("1. 标题字体、字号错误")
    print("2. 正文字体、字号、行间距错误")
    print("3. 各级标题字体错误")
    print("4. 编号跳号：三级标题从1.跳到3.")
    print("5. 编号跳号：一级标题从一、跳到三、")
    print("6. 编号格式错误：三级标题用了(1)格式")
    print("7. 附件格式错误：没有左空二字")
    print("8. 成文日期格式错误：位置居中，用了中文数字")

if __name__ == "__main__":
    create_test_document()
