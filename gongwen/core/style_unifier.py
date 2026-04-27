"""
格式统一模块
将文档格式统一为GB/T 9704-2012国家标准
"""
from typing import List, Dict, Any
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

from gongwen.core.document import DocumentHandler
from gongwen.models.enums import ParagraphType
from gongwen.models.constants import (
    # 页面设置
    LEFT_MARGIN, RIGHT_MARGIN, TOP_MARGIN, BOTTOM_MARGIN,
    PAGE_WIDTH, PAGE_HEIGHT, HEADER_DISTANCE, FOOTER_DISTANCE,
    # 字体
    FONT_TITLE, FONT_HEADING1, FONT_HEADING2, FONT_HEADING3, FONT_HEADING4, FONT_HEADING5, FONT_BODY,
    FONT_SIZE_TITLE, FONT_SIZE_HEADING1, FONT_SIZE_HEADING2, FONT_SIZE_HEADING3, FONT_SIZE_HEADING4, FONT_SIZE_HEADING5, FONT_SIZE_BODY,
    # 段落格式
    LINE_SPACING, FIRST_LINE_INDENT,
    HEADING1_SPACE_BEFORE, HEADING1_SPACE_AFTER,
    HEADING2_SPACE_BEFORE, HEADING2_SPACE_AFTER,
    HEADING3_SPACE_BEFORE, HEADING3_SPACE_AFTER,
    # 特殊元素
    ATTACHMENT_INDENT, DATE_RIGHT_INDENT
)
from gongwen.models.exceptions import StyleApplyError


class StyleUnifier:
    """格式统一器类"""

    def __init__(self, document_handler: DocumentHandler, paragraph_types: List[ParagraphType] = None):
        """
        初始化格式统一器
        :param document_handler: 文档处理器对象
        :param paragraph_types: 段落类型列表，如果为None则自动识别
        """
        self.doc_handler = document_handler
        self.paragraph_types = paragraph_types
        self.modifications: List[Dict[str, Any]] = []  # 修改记录

    def unify_format(self) -> Dict[str, Any]:
        """
        执行完整的格式统一
        :return: 统一报告
        """
        self.modifications.clear()

        # 如果没有提供段落类型，先自动识别
        if self.paragraph_types is None:
            from gongwen.core.format_checker import FormatChecker
            checker = FormatChecker(self.doc_handler)
            checker.check()
            self.paragraph_types = [ParagraphType(t) for t in checker.paragraph_types]

        # 1. 统一页面设置
        self._unify_page_settings()

        # 2. 统一各段落格式
        for i, paragraph in self.doc_handler.iter_paragraphs():
            para_type = self.paragraph_types[i]

            try:
                if para_type == ParagraphType.TITLE:
                    self._apply_title_style(paragraph, i)
                elif para_type == ParagraphType.HEADING1:
                    self._apply_heading1_style(paragraph, i)
                elif para_type == ParagraphType.HEADING2:
                    self._apply_heading2_style(paragraph, i)
                elif para_type == ParagraphType.HEADING3:
                    self._apply_heading3_style(paragraph, i)
                elif para_type == ParagraphType.HEADING4:
                    self._apply_heading4_style(paragraph, i)
                elif para_type == ParagraphType.HEADING5:
                    self._apply_heading5_style(paragraph, i)
                elif para_type == ParagraphType.BODY:
                    self._apply_body_style(paragraph, i)
                elif para_type == ParagraphType.ATTACHMENT:
                    self._apply_attachment_style(paragraph, i)
                elif para_type == ParagraphType.DATE:
                    self._apply_date_style(paragraph, i)
                elif para_type == ParagraphType.EMPTY:
                    # 空行不需要特殊处理
                    pass
            except Exception as e:
                raise StyleApplyError(para_type.value, f"应用样式到第{i+1}段失败：{str(e)}") from e

        # 生成报告
        report = self._generate_report()
        return report

    def _unify_page_settings(self) -> None:
        """统一页面设置"""
        # 设置页面大小
        self.doc_handler.set_page_size(PAGE_WIDTH, PAGE_HEIGHT)

        # 设置页边距
        self.doc_handler.set_page_margins(
            left=LEFT_MARGIN,
            right=RIGHT_MARGIN,
            top=TOP_MARGIN,
            bottom=BOTTOM_MARGIN,
            header=HEADER_DISTANCE,
            footer=FOOTER_DISTANCE
        )

        self.modifications.append({
            "type": "page_settings",
            "description": "统一页面设置为A4纸，标准页边距"
        })

    def _apply_title_style(self, paragraph, index: int) -> None:
        """应用主标题样式"""
        # 设置字体
        for run in paragraph.runs:
            self.doc_handler.set_font(
                run,
                font_name=FONT_TITLE,
                font_size=FONT_SIZE_TITLE,
                bold=True
            )

        # 设置段落格式
        self.doc_handler.set_paragraph_format(
            paragraph,
            line_spacing=LINE_SPACING,
            alignment=WD_PARAGRAPH_ALIGNMENT.CENTER,
            space_before=HEADING1_SPACE_BEFORE,
            space_after=HEADING1_SPACE_AFTER
        )

        self.modifications.append({
            "type": "style_apply",
            "paragraph_index": index,
            "paragraph_type": "title",
            "description": "应用主标题样式"
        })

    def _apply_heading1_style(self, paragraph, index: int) -> None:
        """应用一级标题样式"""
        # 设置字体
        for run in paragraph.runs:
            self.doc_handler.set_font(
                run,
                font_name=FONT_HEADING1,
                font_size=FONT_SIZE_HEADING1,
                bold=True
            )

        # 设置段落格式
        self.doc_handler.set_paragraph_format(
            paragraph,
            line_spacing=LINE_SPACING,
            space_before=HEADING1_SPACE_BEFORE,
            space_after=HEADING1_SPACE_AFTER,
            first_line_indent=FIRST_LINE_INDENT
        )

        self.modifications.append({
            "type": "style_apply",
            "paragraph_index": index,
            "paragraph_type": "heading1",
            "description": "应用一级标题样式"
        })

    def _apply_heading2_style(self, paragraph, index: int) -> None:
        """应用二级标题样式"""
        # 设置字体
        for run in paragraph.runs:
            self.doc_handler.set_font(
                run,
                font_name=FONT_HEADING2,
                font_size=FONT_SIZE_HEADING2,
                bold=False
            )

        # 设置段落格式
        self.doc_handler.set_paragraph_format(
            paragraph,
            line_spacing=LINE_SPACING,
            space_before=HEADING2_SPACE_BEFORE,
            space_after=HEADING2_SPACE_AFTER,
            first_line_indent=FIRST_LINE_INDENT
        )

        self.modifications.append({
            "type": "style_apply",
            "paragraph_index": index,
            "paragraph_type": "heading2",
            "description": "应用二级标题样式"
        })

    def _apply_heading3_style(self, paragraph, index: int) -> None:
        """应用三级标题样式"""
        # 设置字体
        for run in paragraph.runs:
            self.doc_handler.set_font(
                run,
                font_name=FONT_HEADING3,
                font_size=FONT_SIZE_HEADING3,
                bold=False
            )

        # 设置段落格式
        self.doc_handler.set_paragraph_format(
            paragraph,
            line_spacing=LINE_SPACING,
            space_before=HEADING3_SPACE_BEFORE,
            space_after=HEADING3_SPACE_AFTER,
            first_line_indent=FIRST_LINE_INDENT
        )

        self.modifications.append({
            "type": "style_apply",
            "paragraph_index": index,
            "paragraph_type": "heading3",
            "description": "应用三级标题样式"
        })

    def _apply_heading4_style(self, paragraph, index: int) -> None:
        """应用四级标题样式"""
        # 设置字体
        for run in paragraph.runs:
            self.doc_handler.set_font(
                run,
                font_name=FONT_HEADING4,
                font_size=FONT_SIZE_HEADING4,
                bold=False
            )

        # 设置段落格式
        self.doc_handler.set_paragraph_format(
            paragraph,
            line_spacing=LINE_SPACING,
            first_line_indent=FIRST_LINE_INDENT
        )

        self.modifications.append({
            "type": "style_apply",
            "paragraph_index": index,
            "paragraph_type": "heading4",
            "description": "应用四级标题样式"
        })

    def _apply_heading5_style(self, paragraph, index: int) -> None:
        """应用五级标题样式"""
        # 设置字体
        for run in paragraph.runs:
            self.doc_handler.set_font(
                run,
                font_name=FONT_HEADING5,
                font_size=FONT_SIZE_HEADING5,
                bold=False
            )

        # 设置段落格式
        self.doc_handler.set_paragraph_format(
            paragraph,
            line_spacing=LINE_SPACING,
            first_line_indent=FIRST_LINE_INDENT
        )

        self.modifications.append({
            "type": "style_apply",
            "paragraph_index": index,
            "paragraph_type": "heading5",
            "description": "应用五级标题样式"
        })

    def _apply_body_style(self, paragraph, index: int) -> None:
        """应用正文样式"""
        # 设置字体
        for run in paragraph.runs:
            self.doc_handler.set_font(
                run,
                font_name=FONT_BODY,
                font_size=FONT_SIZE_BODY,
                bold=False
            )

        # 设置段落格式
        self.doc_handler.set_paragraph_format(
            paragraph,
            line_spacing=LINE_SPACING,
            first_line_indent=FIRST_LINE_INDENT,
            alignment=WD_PARAGRAPH_ALIGNMENT.JUSTIFY
        )

        self.modifications.append({
            "type": "style_apply",
            "paragraph_index": index,
            "paragraph_type": "body",
            "description": "应用正文样式"
        })

    def _apply_attachment_style(self, paragraph, index: int) -> None:
        """应用附件样式"""
        # 设置字体
        for run in paragraph.runs:
            self.doc_handler.set_font(
                run,
                font_name=FONT_BODY,
                font_size=FONT_SIZE_BODY,
                bold=False
            )

        # 设置段落格式（左空二字）
        self.doc_handler.set_paragraph_format(
            paragraph,
            line_spacing=LINE_SPACING,
            first_line_indent=ATTACHMENT_INDENT
        )

        self.modifications.append({
            "type": "style_apply",
            "paragraph_index": index,
            "paragraph_type": "attachment",
            "description": "应用附件样式"
        })

    def _apply_date_style(self, paragraph, index: int) -> None:
        """应用成文日期样式"""
        # 设置字体
        for run in paragraph.runs:
            self.doc_handler.set_font(
                run,
                font_name=FONT_BODY,
                font_size=FONT_SIZE_BODY,
                bold=False
            )

        # 设置段落格式（右空4字，右对齐）
        self.doc_handler.set_paragraph_format(
            paragraph,
            line_spacing=LINE_SPACING,
            alignment=WD_PARAGRAPH_ALIGNMENT.RIGHT,
            right_indent=DATE_RIGHT_INDENT
        )

        self.modifications.append({
            "type": "style_apply",
            "paragraph_index": index,
            "paragraph_type": "date",
            "description": "应用成文日期样式"
        })

    def _generate_report(self) -> Dict[str, Any]:
        """
        生成格式统一报告
        :return: 报告字典
        """
        # 统计各类修改数量
        style_count = sum(1 for m in self.modifications if m["type"] == "style_apply")
        page_count = sum(1 for m in self.modifications if m["type"] == "page_settings")

        report = {
            "summary": {
                "total_modifications": len(self.modifications),
                "style_applications": style_count,
                "page_settings_modified": page_count > 0
            },
            "modifications": self.modifications,
            "message": f"格式统一完成，共应用了{style_count}个段落样式，"
                       f"{'已' if page_count else '未'}修改页面设置"
        }

        return report

    @staticmethod
    def format_unify_report(report: Dict[str, Any], show_details: bool = True) -> str:
        """
        格式化统一报告为可读字符串
        :param report: 统一报告字典
        :param show_details: 是否显示详细修改信息
        :return: 格式化后的报告字符串
        """
        lines = []
        lines.append("=" * 60)
        lines.append("格式统一报告")
        lines.append("=" * 60)

        summary = report["summary"]
        lines.append(f"总修改数：{summary['total_modifications']}")
        lines.append(f"段落样式应用：{summary['style_applications']}个段落")
        lines.append(f"页面设置修改：{'是' if summary['page_settings_modified'] else '否'}")
        lines.append(f"统一结果：{report['message']}")
        lines.append("")

        if show_details and report["modifications"]:
            lines.append("详细修改记录：")
            lines.append("-" * 60)

            for mod in report["modifications"]:
                if mod["type"] == "page_settings":
                    lines.append(f"全局：{mod['description']}")
                else:
                    lines.append(f"第{mod['paragraph_index'] + 1}段：{mod['description']}")

            lines.append("")
            lines.append("=" * 60)

        return '\n'.join(lines)
