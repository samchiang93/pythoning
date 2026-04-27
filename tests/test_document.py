"""
文档操作模块测试
"""
import os
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

from gongwen.core.document import DocumentHandler
from gongwen.models.exceptions import DocumentReadError, UnsupportedFormatError, DocumentSaveError


class TestDocumentHandler:
    """DocumentHandler类测试"""

    def test_load_existing_docx(self, temp_docx_file):
        """测试加载已存在的docx文件"""
        handler = DocumentHandler(temp_docx_file)
        assert handler.document is not None
        assert len(handler.paragraphs) > 0

    def test_load_nonexistent_file(self):
        """测试加载不存在的文件"""
        try:
            DocumentHandler("nonexistent.docx")
            assert False, "应该抛出DocumentReadError异常"
        except DocumentReadError as e:
            assert "不存在" in e.message

    def test_load_non_docx_file(self, tmp_path):
        """测试加载非docx格式的文件"""
        txt_file = tmp_path / "test.txt"
        txt_file.write_text("这是文本文件")

        try:
            DocumentHandler(str(txt_file))
            assert False, "应该抛出UnsupportedFormatError异常"
        except UnsupportedFormatError as e:
            assert "仅支持.docx格式" in e.message

    def test_save_document(self, temp_docx_file, tmp_path):
        """测试保存文档"""
        handler = DocumentHandler(temp_docx_file)
        output_path = str(tmp_path / "output.docx")

        handler.save(output_path)
        assert os.path.exists(output_path)

        # 验证保存的文件可以正常打开
        doc = Document(output_path)
        assert len(doc.paragraphs) > 0

    def test_get_paragraph_text(self, temp_docx_file):
        """测试获取段落文本"""
        handler = DocumentHandler(temp_docx_file)
        # 第一段是标题"测试文档"
        assert "测试文档" in handler.get_paragraph_text(0)
        # 第二段是"这是第一段正文。"
        assert handler.get_paragraph_text(1) == "这是第一段正文。"

    def test_set_paragraph_text(self, temp_docx_file):
        """测试设置段落文本"""
        handler = DocumentHandler(temp_docx_file)
        new_text = "修改后的文本"
        handler.set_paragraph_text(1, new_text)
        assert handler.get_paragraph_text(1) == new_text

    def test_replace_paragraph_start(self, temp_docx_file):
        """测试替换段落开头文本"""
        handler = DocumentHandler(temp_docx_file)
        # 第三段是"一、一级标题1"
        assert handler.get_paragraph_text(2) == "一、一级标题1"

        # 替换开头
        success = handler.replace_paragraph_start(2, "一、", "二、")
        assert success
        assert handler.get_paragraph_text(2) == "二、一级标题1"

        # 替换不存在的开头
        success = handler.replace_paragraph_start(2, "不存在的", "替换")
        assert not success
        assert handler.get_paragraph_text(2) == "二、一级标题1"

    def test_set_font(self, temp_docx_file):
        """测试设置字体"""
        handler = DocumentHandler(temp_docx_file)
        paragraph = handler.get_paragraph(0)
        run = paragraph.runs[0]

        # 设置字体
        handler.set_font(run, "黑体", Pt(16), bold=True)

        assert run.font.name == "黑体"
        assert run.font.size == Pt(16)
        assert run.font.bold is True

    def test_set_paragraph_format(self, temp_docx_file):
        """测试设置段落格式"""
        handler = DocumentHandler(temp_docx_file)
        paragraph = handler.get_paragraph(1)

        # 设置格式
        handler.set_paragraph_format(
            paragraph,
            line_spacing=Pt(29.6),
            first_line_indent=Cm(0.74),
            alignment=WD_PARAGRAPH_ALIGNMENT.JUSTIFY,
            space_before=Pt(12),
            space_after=Pt(12)
        )

        assert paragraph.paragraph_format.line_spacing == Pt(29.6)
        assert paragraph.paragraph_format.first_line_indent == Cm(0.74)
        assert paragraph.paragraph_format.alignment == WD_PARAGRAPH_ALIGNMENT.JUSTIFY
        assert paragraph.paragraph_format.space_before == Pt(12)
        assert paragraph.paragraph_format.space_after == Pt(12)

    def test_set_page_margins(self, temp_docx_file):
        """测试设置页边距"""
        handler = DocumentHandler(temp_docx_file)

        handler.set_page_margins(
            left=Cm(2.8),
            right=Cm(2.6),
            top=Cm(3.7),
            bottom=Cm(3.5)
        )

        section = handler.sections[0]
        assert section.left_margin == Cm(2.8)
        assert section.right_margin == Cm(2.6)
        assert section.top_margin == Cm(3.7)
        assert section.bottom_margin == Cm(3.5)

    def test_iter_paragraphs(self, temp_docx_file):
        """测试迭代段落"""
        handler = DocumentHandler(temp_docx_file)
        paragraphs = list(handler.iter_paragraphs())

        assert len(paragraphs) == len(handler.paragraphs)
        for i, (idx, para) in enumerate(paragraphs):
            assert idx == i
            assert para == handler.get_paragraph(i)

    def test_insert_paragraph(self, temp_docx_file):
        """测试插入段落"""
        handler = DocumentHandler(temp_docx_file)
        original_count = len(handler.paragraphs)

        new_para = handler.insert_paragraph(1, "插入的段落", "Body Text")
        assert len(handler.paragraphs) == original_count + 1
        assert new_para.text == "插入的段落"
        assert handler.get_paragraph_text(1) == "插入的段落"

    def test_delete_paragraph(self, temp_docx_file):
        """测试删除段落"""
        handler = DocumentHandler(temp_docx_file)
        original_count = len(handler.paragraphs)
        text_to_delete = handler.get_paragraph_text(1)

        handler.delete_paragraph(1)
        assert len(handler.paragraphs) == original_count - 1
        assert handler.get_paragraph_text(1) != text_to_delete

    def test_find_paragraphs(self, temp_docx_file):
        """测试查找包含关键词的段落"""
        handler = DocumentHandler(temp_docx_file)
        results = handler.find_paragraphs("一级标题")
        # 应该找到2个段落："一、一级标题1"和"二、一级标题2"
        assert len(results) == 2
        assert results == [2, 4]
