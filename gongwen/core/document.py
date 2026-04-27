"""
Word文档操作封装模块
基于python-docx封装，提供文档读写、段落操作、样式设置等基础功能
"""
import os
from typing import List, Dict, Any, Optional, Tuple
from docx import Document
from docx.document import Document as DocumentType
from docx.section import Section
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT, WD_LINE_SPACING
from docx.oxml.ns import qn

from gongwen.models.exceptions import DocumentReadError, DocumentSaveError, UnsupportedFormatError
from gongwen.models.constants import FONT_ENGLISH


class DocumentHandler:
    """文档处理器类，封装Word文档的所有基本操作"""

    def __init__(self, file_path: Optional[str] = None):
        """
        初始化文档处理器
        :param file_path: 要打开的Word文档路径，如果为None则创建新文档
        """
        self.file_path = file_path
        self.document: Optional[DocumentType] = None
        self._paragraphs: Optional[List[Paragraph]] = None
        self._sections: Optional[List[Section]] = None

        if file_path:
            self.load(file_path)

    def load(self, file_path: str) -> None:
        """
        加载Word文档
        :param file_path: 文档路径
        """
        if not os.path.exists(file_path):
            raise DocumentReadError(file_path, f"文件不存在: {file_path}")

        if not file_path.lower().endswith('.docx'):
            raise UnsupportedFormatError(file_path)

        try:
            self.document = Document(file_path)
            self._paragraphs = self.document.paragraphs
            self._sections = self.document.sections
        except Exception as e:
            raise DocumentReadError(file_path, f"读取文档失败: {str(e)}") from e

    def save(self, file_path: Optional[str] = None) -> None:
        """
        保存文档
        :param file_path: 保存路径，如果为None则覆盖原文件
        """
        save_path = file_path or self.file_path
        if not save_path:
            raise DocumentSaveError("", "未指定保存路径")

        try:
            self.document.save(save_path)
        except Exception as e:
            raise DocumentSaveError(save_path, f"保存文档失败: {str(e)}") from e

    @property
    def paragraphs(self) -> List[Paragraph]:
        """获取所有段落"""
        return self._paragraphs

    @property
    def sections(self) -> List[Section]:
        """获取所有节"""
        return self._sections

    def get_paragraph(self, index: int) -> Paragraph:
        """
        获取指定索引的段落
        :param index: 段落索引
        :return: 段落对象
        """
        if index < 0 or index >= len(self._paragraphs):
            raise IndexError(f"段落索引{index}超出范围，文档共有{len(self._paragraphs)}个段落")
        return self._paragraphs[index]

    def get_paragraph_text(self, index: int) -> str:
        """
        获取指定段落的文本内容
        :param index: 段落索引
        :return: 段落文本
        """
        return self.get_paragraph(index).text.strip()

    def set_paragraph_text(self, index: int, text: str) -> None:
        """
        设置段落的文本内容（会清除原有格式）
        :param index: 段落索引
        :param text: 新的文本内容
        """
        paragraph = self.get_paragraph(index)
        paragraph.clear()
        paragraph.add_run(text)

    def replace_paragraph_start(self, index: int, old_start: str, new_start: str) -> bool:
        """
        替换段落开头的文本
        :param index: 段落索引
        :param old_start: 要替换的开头文本
        :param new_start: 新的开头文本
        :return: 是否替换成功
        """
        paragraph = self.get_paragraph(index)
        text = paragraph.text

        if text.startswith(old_start):
            # 保留原格式的替换方式
            if paragraph.runs:
                first_run = paragraph.runs[0]
                if first_run.text.startswith(old_start):
                    # 开头在第一个run中，直接替换
                    first_run.text = new_start + first_run.text[len(old_start):]
                    return True

            # 如果无法按run替换，则清除原有内容，重新添加（可能丢失格式）
            new_text = new_start + text[len(old_start):]
            paragraph.clear()
            run = paragraph.add_run(new_text)
            # 尝试保留原有格式
            if paragraph.runs:
                run.font.name = paragraph.runs[0].font.name
                run.font.size = paragraph.runs[0].font.size
                run.bold = paragraph.runs[0].bold
                run.italic = paragraph.runs[0].italic
            return True

        return False

    @staticmethod
    def set_font(run: Run, font_name: str, font_size: Pt, bold: bool = None) -> None:
        """
        设置文本的字体
        :param run: 文本块对象
        :param font_name: 字体名称
        :param font_size: 字号
        :param bold: 是否加粗，None表示不修改
        """
        # 设置西文字体
        run.font.name = font_name
        # 设置中文字体（必须单独设置）
        run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
        # 设置西文字体（用于字母和数字）
        run._element.rPr.rFonts.set(qn('w:ascii'), FONT_ENGLISH)
        run._element.rPr.rFonts.set(qn('w:hAnsi'), FONT_ENGLISH)

        # 设置字号
        run.font.size = font_size

        # 设置加粗
        if bold is not None:
            run.font.bold = bold

    @staticmethod
    def set_paragraph_format(
        paragraph: Paragraph,
        line_spacing: Pt = None,
        first_line_indent: Cm = None,
        alignment: WD_PARAGRAPH_ALIGNMENT = None,
        space_before: Pt = None,
        space_after: Pt = None
    ) -> None:
        """
        设置段落格式
        :param paragraph: 段落对象
        :param line_spacing: 行间距
        :param first_line_indent: 首行缩进
        :param alignment: 对齐方式
        :param space_before: 段前间距
        :param space_after: 段后间距
        """
        para_format = paragraph.paragraph_format

        if line_spacing is not None:
            para_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            para_format.line_spacing = line_spacing

        if first_line_indent is not None:
            para_format.first_line_indent = first_line_indent

        if alignment is not None:
            para_format.alignment = alignment

        if space_before is not None:
            para_format.space_before = space_before

        if space_after is not None:
            para_format.space_after = space_after

    def set_page_margins(
        self,
        left: Cm = None,
        right: Cm = None,
        top: Cm = None,
        bottom: Cm = None,
        header: Cm = None,
        footer: Cm = None
    ) -> None:
        """
        设置页面边距
        :param left: 左边距
        :param right: 右边距
        :param top: 上边距
        :param bottom: 下边距
        :param header: 页眉距离
        :param footer: 页脚距离
        """
        for section in self._sections:
            if left is not None:
                section.left_margin = left
            if right is not None:
                section.right_margin = right
            if top is not None:
                section.top_margin = top
            if bottom is not None:
                section.bottom_margin = bottom
            if header is not None:
                section.header_distance = header
            if footer is not None:
                section.footer_distance = footer

    def set_page_size(self, width: Cm, height: Cm) -> None:
        """
        设置页面大小
        :param width: 页面宽度
        :param height: 页面高度
        """
        for section in self._sections:
            section.page_width = width
            section.page_height = height

    def get_all_text(self) -> str:
        """获取文档的所有纯文本内容"""
        return '\n'.join([para.text for para in self._paragraphs])

    def insert_paragraph(self, index: int, text: str, style: str = None) -> Paragraph:
        """
        在指定位置插入段落
        :param index: 插入位置的索引
        :param text: 段落文本
        :param style: 样式名称
        :return: 新创建的段落对象
        """
        if index < 0 or index > len(self._paragraphs):
            raise IndexError(f"插入位置{index}超出范围，文档共有{len(self._paragraphs)}个段落")

        paragraph = self.document._body.insert_paragraph_before(text, index)
        if style:
            paragraph.style = style

        # 更新段落缓存
        self._paragraphs = self.document.paragraphs
        return paragraph

    def delete_paragraph(self, index: int) -> None:
        """
        删除指定索引的段落
        :param index: 段落索引
        """
        paragraph = self.get_paragraph(index)
        p = paragraph._element
        p.getparent().remove(p)
        p._p = p._element = None

        # 更新段落缓存
        self._paragraphs = self.document.paragraphs

    def find_paragraphs(self, keyword: str, case_sensitive: bool = False) -> List[int]:
        """
        查找包含指定关键词的段落
        :param keyword: 要查找的关键词
        :param case_sensitive: 是否区分大小写
        :return: 匹配的段落索引列表
        """
        results = []
        for i, para in enumerate(self._paragraphs):
            text = para.text if case_sensitive else para.text.lower()
            key = keyword if case_sensitive else keyword.lower()
            if key in text:
                results.append(i)
        return results

    def iter_paragraphs(self) -> Tuple[int, Paragraph]:
        """
        迭代所有段落，返回索引和段落对象
        :return: (段落索引, 段落对象)
        """
        for i, para in enumerate(self._paragraphs):
            yield i, para
