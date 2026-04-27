"""
格式检查模块
检查文档是否符合GB/T 9704-2012国家标准，生成详细的检查报告
"""
import re
from typing import List, Dict, Any, Tuple, Optional
from docx.shared import Pt, Cm
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

from gongwen.core.document import DocumentHandler
from gongwen.models.enums import ErrorType, ParagraphType, Severity
from gongwen.models.constants import (
    # 页面设置
    LEFT_MARGIN, RIGHT_MARGIN, TOP_MARGIN, BOTTOM_MARGIN,
    PAGE_WIDTH, PAGE_HEIGHT,
    # 字体
    FONT_TITLE, FONT_HEADING1, FONT_HEADING2, FONT_HEADING3, FONT_HEADING4, FONT_HEADING5, FONT_BODY,
    FONT_SIZE_TITLE, FONT_SIZE_HEADING1, FONT_SIZE_HEADING2, FONT_SIZE_HEADING3, FONT_SIZE_HEADING4, FONT_SIZE_HEADING5, FONT_SIZE_BODY,
    # 段落格式
    LINE_SPACING, FIRST_LINE_INDENT,
    HEADING1_SPACE_BEFORE, HEADING1_SPACE_AFTER,
    HEADING2_SPACE_BEFORE, HEADING2_SPACE_AFTER,
    HEADING3_SPACE_BEFORE, HEADING3_SPACE_AFTER,
    # 编号模式
    NUMBERING_PATTERNS,
    # 特殊元素
    ATTACHMENT_PREFIX, DATE_FORMAT
)


class FormatChecker:
    """格式检查器类"""

    def __init__(self, document_handler: DocumentHandler):
        """
        初始化格式检查器
        :param document_handler: 文档处理器对象
        """
        self.doc_handler = document_handler
        self.errors: List[Dict[str, Any]] = []
        self.paragraph_types: List[ParagraphType] = []

    def check(self) -> Dict[str, Any]:
        """
        执行完整的格式检查
        :return: 检查报告，包含错误列表、统计信息等
        """
        self.errors.clear()
        self.paragraph_types.clear()

        # 检查页面设置
        self._check_page_settings()

        # 检查所有段落
        for i, paragraph in self.doc_handler.iter_paragraphs():
            # 判断段落类型
            para_type = self._determine_paragraph_type(paragraph, i)
            self.paragraph_types.append(para_type)

            # 根据段落类型进行对应的检查
            if para_type == ParagraphType.TITLE:
                self._check_title(paragraph, i)
            elif para_type == ParagraphType.HEADING1:
                self._check_heading1(paragraph, i)
            elif para_type == ParagraphType.HEADING2:
                self._check_heading2(paragraph, i)
            elif para_type == ParagraphType.HEADING3:
                self._check_heading3(paragraph, i)
            elif para_type == ParagraphType.HEADING4:
                self._check_heading4(paragraph, i)
            elif para_type == ParagraphType.HEADING5:
                self._check_heading5(paragraph, i)
            elif para_type == ParagraphType.BODY:
                self._check_body(paragraph, i)
            elif para_type == ParagraphType.ATTACHMENT:
                self._check_attachment(paragraph, i)
            elif para_type == ParagraphType.DATE:
                self._check_date(paragraph, i)

        # 生成报告
        report = self._generate_report()
        return report

    def _check_page_settings(self) -> None:
        """检查页面设置"""
        for i, section in enumerate(self.doc_handler.sections):
            # 检查页面大小（部分文档section属性可能为None）
            page_width = section.page_width
            page_height = section.page_height
            if page_width is not None and abs(page_width - PAGE_WIDTH) > Cm(0.1):
                self._add_error(
                    error_type=ErrorType.PAGE_SIZE_ERROR,
                    paragraph_index=None,
                    message=f"第{i+1}节页面宽度不符合标准：应为{PAGE_WIDTH.cm}cm，实际为{page_width.cm:.1f}cm",
                    severity=Severity.ERROR
                )
            if page_height is not None and abs(page_height - PAGE_HEIGHT) > Cm(0.1):
                self._add_error(
                    error_type=ErrorType.PAGE_SIZE_ERROR,
                    paragraph_index=None,
                    message=f"第{i+1}节页面高度不符合标准：应为{PAGE_HEIGHT.cm}cm，实际为{page_height.cm:.1f}cm",
                    severity=Severity.ERROR
                )

            # 检查页边距
            left_margin = section.left_margin
            right_margin = section.right_margin
            top_margin = section.top_margin
            bottom_margin = section.bottom_margin
            if left_margin is not None and abs(left_margin - LEFT_MARGIN) > Cm(0.1):
                self._add_error(
                    error_type=ErrorType.PAGE_MARGIN_ERROR,
                    paragraph_index=None,
                    message=f"第{i+1}节左边距不符合标准：应为{LEFT_MARGIN.cm}cm，实际为{left_margin.cm:.1f}cm",
                    severity=Severity.ERROR
                )
            if right_margin is not None and abs(right_margin - RIGHT_MARGIN) > Cm(0.1):
                self._add_error(
                    error_type=ErrorType.PAGE_MARGIN_ERROR,
                    paragraph_index=None,
                    message=f"第{i+1}节右边距不符合标准：应为{RIGHT_MARGIN.cm}cm，实际为{right_margin.cm:.1f}cm",
                    severity=Severity.ERROR
                )
            if top_margin is not None and abs(top_margin - TOP_MARGIN) > Cm(0.1):
                self._add_error(
                    error_type=ErrorType.PAGE_MARGIN_ERROR,
                    paragraph_index=None,
                    message=f"第{i+1}节上边距不符合标准：应为{TOP_MARGIN.cm}cm，实际为{top_margin.cm:.1f}cm",
                    severity=Severity.ERROR
                )
            if bottom_margin is not None and abs(bottom_margin - BOTTOM_MARGIN) > Cm(0.1):
                self._add_error(
                    error_type=ErrorType.PAGE_MARGIN_ERROR,
                    paragraph_index=None,
                    message=f"第{i+1}节下边距不符合标准：应为{BOTTOM_MARGIN.cm}cm，实际为{bottom_margin.cm:.1f}cm",
                    severity=Severity.ERROR
                )

    def _determine_paragraph_type(self, paragraph, index: int) -> ParagraphType:
        """
        判断段落类型
        :param paragraph: 段落对象
        :param index: 段落索引
        :return: 段落类型
        """
        text = paragraph.text.strip()

        # 空行
        if not text:
            return ParagraphType.EMPTY

        # 检查是否是附件行
        if text.startswith(ATTACHMENT_PREFIX):
            return ParagraphType.ATTACHMENT

        # 检查是否是成文日期（匹配类似"2023年10月1日"的格式）
        date_pattern = r'^\d{4}年\d{1,2}月\d{1,2}日$'
        if re.match(date_pattern, text):
            return ParagraphType.DATE

        # 方式1：通过样式名识别标题（支持Word自动编号的标题）
        style_name = paragraph.style.name.lower() if paragraph.style.name else ""
        # 一级标题样式名匹配
        if any(keyword in style_name for keyword in ["heading 1", "标题 1", "标题1", "一级标题", "heading1"]):
            return ParagraphType.HEADING1
        # 二级标题样式名匹配
        elif any(keyword in style_name for keyword in ["heading 2", "标题 2", "标题2", "二级标题", "heading2"]):
            return ParagraphType.HEADING2
        # 三级标题样式名匹配
        elif any(keyword in style_name for keyword in ["heading 3", "标题 3", "标题3", "三级标题", "heading3"]):
            return ParagraphType.HEADING3
        # 四级标题样式名匹配
        elif any(keyword in style_name for keyword in ["heading 4", "标题 4", "标题4", "四级标题", "heading4"]):
            return ParagraphType.HEADING4
        # 五级标题样式名匹配
        elif any(keyword in style_name for keyword in ["heading 5", "标题 5", "标题5", "五级标题", "heading5"]):
            return ParagraphType.HEADING5

        # 方式2：通过编号正则识别标题（支持手动输入编号的标题）
        for pattern, level in NUMBERING_PATTERNS:
            if re.match(pattern, text):
                if level == 1:
                    return ParagraphType.HEADING1
                elif level == 2:
                    return ParagraphType.HEADING2
                elif level == 3:
                    return ParagraphType.HEADING3
                elif level == 4:
                    return ParagraphType.HEADING4
                elif level == 5:
                    return ParagraphType.HEADING5

        # 文档前几段可能是主标题（放宽规则：前10段、长度<100字、居中对齐，包含报告/方案/规划关键词优先）
        if (index < 10
            and len(text) < 100
            and paragraph.alignment == WD_PARAGRAPH_ALIGNMENT.CENTER):
            # 包含报告/方案/规划/研究/纪要等公文标题关键词，直接识别为主标题
            if any(keyword in text for keyword in ["报告", "方案", "规划", "研究", "纪要", "通知", "通报", "决定", "批复"]):
                return ParagraphType.TITLE
            # 纯文字不长的居中段落，也识别为主标题
            if len(text) < 50:
                return ParagraphType.TITLE

        # 默认为正文
        return ParagraphType.BODY

    def _check_title(self, paragraph, index: int) -> None:
        """检查主标题格式"""
        self._check_paragraph_basic(
            paragraph, index,
            expected_font=FONT_TITLE,
            expected_size=FONT_SIZE_TITLE,
            expected_bold=True,
            expected_alignment=WD_PARAGRAPH_ALIGNMENT.CENTER,
            expected_line_spacing=LINE_SPACING
        )

    def _check_heading1(self, paragraph, index: int) -> None:
        """检查一级标题格式"""
        self._check_paragraph_basic(
            paragraph, index,
            expected_font=FONT_HEADING1,
            expected_size=FONT_SIZE_HEADING1,
            expected_bold=True,
            expected_line_spacing=LINE_SPACING,
            expected_space_before=HEADING1_SPACE_BEFORE,
            expected_space_after=HEADING1_SPACE_AFTER
        )

        # 检查编号格式是否为"一、"
        text = paragraph.text.strip()
        if not re.match(r'^[一二三四五六七八九十]+、', text):
            self._add_error(
                error_type=ErrorType.NUMBERING_FORMAT_ERROR,
                paragraph_index=index,
                message=f"一级标题编号格式错误：应为\"一、\"格式，实际为\"{text[:3]}...\"",
                severity=Severity.ERROR
            )

    def _check_heading2(self, paragraph, index: int) -> None:
        """检查二级标题格式"""
        self._check_paragraph_basic(
            paragraph, index,
            expected_font=FONT_HEADING2,
            expected_size=FONT_SIZE_HEADING2,
            expected_bold=False,
            expected_line_spacing=LINE_SPACING,
            expected_space_before=HEADING2_SPACE_BEFORE,
            expected_space_after=HEADING2_SPACE_AFTER
        )

        # 检查编号格式是否为"(一)"
        text = paragraph.text.strip()
        if not re.match(r'^\([一二三四五六七八九十]+\)', text):
            self._add_error(
                error_type=ErrorType.NUMBERING_FORMAT_ERROR,
                paragraph_index=index,
                message=f"二级标题编号格式错误：应为\"(一)\"格式，实际为\"{text[:4]}...\"",
                severity=Severity.ERROR
            )

    def _check_heading3(self, paragraph, index: int) -> None:
        """检查三级标题格式"""
        self._check_paragraph_basic(
            paragraph, index,
            expected_font=FONT_HEADING3,
            expected_size=FONT_SIZE_HEADING3,
            expected_bold=False,
            expected_line_spacing=LINE_SPACING,
            expected_space_before=HEADING3_SPACE_BEFORE,
            expected_space_after=HEADING3_SPACE_AFTER
        )

        # 检查编号格式是否为"1."
        text = paragraph.text.strip()
        if not re.match(r'^\d+\.', text):
            self._add_error(
                error_type=ErrorType.NUMBERING_FORMAT_ERROR,
                paragraph_index=index,
                message=f"三级标题编号格式错误：应为\"1.\"格式，实际为\"{text[:3]}...\"",
                severity=Severity.ERROR
            )

    def _check_heading4(self, paragraph, index: int) -> None:
        """检查四级标题格式"""
        self._check_paragraph_basic(
            paragraph, index,
            expected_font=FONT_HEADING4,
            expected_size=FONT_SIZE_HEADING4,
            expected_bold=False,
            expected_line_spacing=LINE_SPACING
        )

        # 检查编号格式是否为"(1)"
        text = paragraph.text.strip()
        if not re.match(r'^\(\d+\)', text):
            self._add_error(
                error_type=ErrorType.NUMBERING_FORMAT_ERROR,
                paragraph_index=index,
                message=f"四级标题编号格式错误：应为\"(1)\"格式，实际为\"{text[:4]}...\"",
                severity=Severity.ERROR
            )

    def _check_heading5(self, paragraph, index: int) -> None:
        """检查五级标题格式"""
        self._check_paragraph_basic(
            paragraph, index,
            expected_font=FONT_HEADING5,
            expected_size=FONT_SIZE_HEADING5,
            expected_bold=False,
            expected_line_spacing=LINE_SPACING
        )

    def _check_body(self, paragraph, index: int) -> None:
        """检查正文格式"""
        self._check_paragraph_basic(
            paragraph, index,
            expected_font=FONT_BODY,
            expected_size=FONT_SIZE_BODY,
            expected_bold=False,
            expected_line_spacing=LINE_SPACING,
            expected_first_line_indent=FIRST_LINE_INDENT
        )

    def _check_attachment(self, paragraph, index: int) -> None:
        """检查附件格式"""
        # 附件行应该左空二字
        left_indent = paragraph.paragraph_format.left_indent or Cm(0)
        if abs(left_indent - FIRST_LINE_INDENT) > Cm(0.1):
            indent_value = left_indent.cm if hasattr(left_indent, 'cm') else 0
            self._add_error(
                error_type=ErrorType.ATTACHMENT_FORMAT_ERROR,
                paragraph_index=index,
                message=f"附件格式错误：应左空二字，实际缩进{indent_value:.1f}cm",
                severity=Severity.ERROR
            )

        # 检查字体格式
        self._check_paragraph_basic(
            paragraph, index,
            expected_font=FONT_BODY,
            expected_size=FONT_SIZE_BODY,
            expected_bold=False,
            expected_line_spacing=LINE_SPACING
        )

    def _check_date(self, paragraph, index: int) -> None:
        """检查成文日期格式"""
        # 成文日期应该右空4字
        right_indent = paragraph.paragraph_format.right_indent or Cm(0)
        if abs(right_indent - Cm(1.48)) > Cm(0.1):
            indent_value = right_indent.cm if hasattr(right_indent, 'cm') else 0
            self._add_error(
                error_type=ErrorType.DATE_POSITION_ERROR,
                paragraph_index=index,
                message=f"成文日期位置错误：应右空4字（1.5cm），实际右缩进{indent_value:.1f}cm",
                severity=Severity.ERROR
            )

        # 检查对齐方式应为右对齐
        if paragraph.alignment != WD_PARAGRAPH_ALIGNMENT.RIGHT:
            self._add_error(
                error_type=ErrorType.DATE_POSITION_ERROR,
                paragraph_index=index,
                message=f"成文日期对齐方式错误：应为右对齐",
                severity=Severity.ERROR
            )

        # 检查字体格式
        self._check_paragraph_basic(
            paragraph, index,
            expected_font=FONT_BODY,
            expected_size=FONT_SIZE_BODY,
            expected_bold=False,
            expected_line_spacing=LINE_SPACING
        )

    def _check_paragraph_basic(
        self,
        paragraph,
        index: int,
        expected_font: str,
        expected_size: Pt,
        expected_bold: bool = None,
        expected_alignment: WD_PARAGRAPH_ALIGNMENT = None,
        expected_line_spacing: Pt = None,
        expected_first_line_indent: Cm = None,
        expected_space_before: Pt = None,
        expected_space_after: Pt = None
    ) -> None:
        """
        检查段落的基本格式（字体、字号、行间距等）
        """
        # 检查字体和字号（检查所有run）
        for run in paragraph.runs:
            # 检查字体名称（中文字体）
            run_font = run.font.name
            if run_font and run_font not in [expected_font, "仿宋_GB2312", "楷体_GB2312", "黑体", "方正小标宋简体"]:
                # 尝试获取中文字体名称
                try:
                    east_asian_font = run._element.rPr.rFonts.get(qn('w:eastAsia'))
                    if east_asian_font and east_asian_font != expected_font:
                        self._add_error(
                            error_type=ErrorType.FONT_NAME_ERROR,
                            paragraph_index=index,
                            message=f"字体错误：应为\"{expected_font}\"，实际为\"{east_asian_font}\"",
                            severity=Severity.ERROR
                        )
                except:
                    self._add_error(
                        error_type=ErrorType.FONT_NAME_ERROR,
                        paragraph_index=index,
                        message=f"字体错误：应为\"{expected_font}\"，实际为\"{run_font}\"",
                        severity=Severity.ERROR
                    )

            # 检查字号
            if run.font.size and abs(run.font.size - expected_size) > Pt(0.5):
                self._add_error(
                    error_type=ErrorType.FONT_SIZE_ERROR,
                    paragraph_index=index,
                    message=f"字号错误：应为{expected_size.pt}磅，实际为{run.font.size.pt}磅",
                    severity=Severity.ERROR
                )

            # 检查加粗
            if expected_bold is not None and run.font.bold != expected_bold:
                self._add_error(
                    error_type=ErrorType.FONT_BOLD_ERROR,
                    paragraph_index=index,
                    message=f"加粗设置错误：应为{'加粗' if expected_bold else '不加粗'}",
                    severity=Severity.ERROR
                )

        # 检查行间距
        if expected_line_spacing is not None:
            line_spacing = paragraph.paragraph_format.line_spacing or Pt(0)
            if abs(line_spacing - expected_line_spacing) > Pt(0.5):
                spacing_value = line_spacing.pt if hasattr(line_spacing, 'pt') else 0
                self._add_error(
                    error_type=ErrorType.LINE_SPACING_ERROR,
                    paragraph_index=index,
                    message=f"行间距错误：应为{expected_line_spacing.pt}磅，实际为{spacing_value:.1f}磅",
                    severity=Severity.ERROR
                )

        # 检查首行缩进
        if expected_first_line_indent is not None:
            first_line_indent = paragraph.paragraph_format.first_line_indent or Cm(0)
            if abs(first_line_indent - expected_first_line_indent) > Cm(0.1):
                indent_value = first_line_indent.cm if hasattr(first_line_indent, 'cm') else 0
                self._add_error(
                    error_type=ErrorType.FIRST_LINE_INDENT_ERROR,
                    paragraph_index=index,
                    message=f"首行缩进错误：应为{expected_first_line_indent.cm}cm（2字符），实际{indent_value:.1f}cm",
                    severity=Severity.ERROR
                )

        # 检查对齐方式
        if expected_alignment is not None and paragraph.alignment != expected_alignment:
            self._add_error(
                error_type=ErrorType.ALIGNMENT_ERROR,
                paragraph_index=index,
                message=f"对齐方式错误：应为{expected_alignment.name}",
                severity=Severity.ERROR
            )

        # 检查段前间距
        if expected_space_before is not None:
            space_before = paragraph.paragraph_format.space_before
            if not space_before or abs(space_before - expected_space_before) > Pt(1):
                self._add_error(
                    error_type=ErrorType.SPACE_BEFORE_ERROR,
                    paragraph_index=index,
                    message=f"段前间距错误：应为{expected_space_before.pt}磅",
                    severity=Severity.WARNING
                )

        # 检查段后间距
        if expected_space_after is not None:
            space_after = paragraph.paragraph_format.space_after
            if not space_after or abs(space_after - expected_space_after) > Pt(1):
                self._add_error(
                    error_type=ErrorType.SPACE_AFTER_ERROR,
                    paragraph_index=index,
                    message=f"段后间距错误：应为{expected_space_after.pt}磅",
                    severity=Severity.WARNING
                )

    def _add_error(
        self,
        error_type: ErrorType,
        paragraph_index: Optional[int],
        message: str,
        severity: Severity = Severity.ERROR
    ) -> None:
        """
        添加错误到错误列表
        :param error_type: 错误类型
        :param paragraph_index: 段落索引，None表示全局错误
        :param message: 错误描述
        :param severity: 严重程度
        """
        self.errors.append({
            "type": error_type.value,
            "paragraph_index": paragraph_index,
            "message": message,
            "severity": severity.value,
            "line_number": paragraph_index + 1 if paragraph_index is not None else None
        })

    def _generate_report(self) -> Dict[str, Any]:
        """
        生成格式检查报告
        :return: 报告字典
        """
        # 统计错误数量
        error_count = sum(1 for e in self.errors if e["severity"] == Severity.ERROR.value)
        warning_count = sum(1 for e in self.errors if e["severity"] == Severity.WARNING.value)
        info_count = sum(1 for e in self.errors if e["severity"] == Severity.INFO.value)

        # 按段落分组错误
        errors_by_paragraph = {}
        for error in self.errors:
            para_idx = error["paragraph_index"]
            if para_idx not in errors_by_paragraph:
                errors_by_paragraph[para_idx] = []
            errors_by_paragraph[para_idx].append(error)

        report = {
            "summary": {
                "total_paragraphs": len(self.paragraph_types),
                "total_errors": error_count,
                "total_warnings": warning_count,
                "total_info": info_count,
                "is_compliant": error_count == 0
            },
            "errors": self.errors,
            "errors_by_paragraph": errors_by_paragraph,
            "paragraph_types": [t.value for t in self.paragraph_types]
        }

        return report

    @staticmethod
    def format_report(report: Dict[str, Any], show_details: bool = True) -> str:
        """
        格式化检查报告为可读字符串
        :param report: 检查报告字典
        :param show_details: 是否显示详细错误信息
        :return: 格式化后的报告字符串
        """
        lines = []
        summary = report["summary"]

        # 报告标题
        lines.append("=" * 60)
        lines.append("公文格式检查报告")
        lines.append("=" * 60)

        # 概览
        lines.append(f"总段落数：{summary['total_paragraphs']}")
        lines.append(f"错误数：{summary['total_errors']}")
        lines.append(f"警告数：{summary['total_warnings']}")
        lines.append(f"符合标准：{'是' if summary['is_compliant'] else '否'}")
        lines.append("")

        if show_details and report["errors"]:
            lines.append("详细错误信息：")
            lines.append("-" * 60)

            # 按段落排序显示错误
            current_para = None
            for error in sorted(report["errors"], key=lambda x: (x["paragraph_index"] is None, x["paragraph_index"])):
                para_idx = error["paragraph_index"]
                if para_idx != current_para:
                    current_para = para_idx
                    if para_idx is None:
                        lines.append("\n[全局错误]")
                    else:
                        lines.append(f"\n[第{para_idx + 1}段]")

                severity = error["severity"].upper()
                lines.append(f"  {severity}: {error['message']}")

            lines.append("")
            lines.append("=" * 60)

        return '\n'.join(lines)
