"""
编号修正核心模块
识别文档中的标题编号，检测并修正错误，仅修改错误部分，不重新生成所有编号
"""
import re
from typing import List, Dict, Any, Tuple, Optional
from docx.text.paragraph import Paragraph

from gongwen.core.document import DocumentHandler
from gongwen.models.enums import ErrorType, ParagraphType
from gongwen.models.constants import (
    NUMBERING_PATTERNS,
    NUMBERING_FORMAT_HEADING1,
    NUMBERING_FORMAT_HEADING2,
    NUMBERING_FORMAT_HEADING3,
    NUMBERING_FORMAT_HEADING4,
    NUMBERING_FORMAT_HEADING5,
    CHINESE_NUMBERS,
    NUMBER_TO_CHINESE
)
from gongwen.models.exceptions import NumberingFixError


class NumberingInfo:
    """编号信息类，存储单个编号的相关信息"""

    def __init__(
        self,
        paragraph_index: int,
        level: int,
        original_text: str,
        number_value: int,
        full_number: str = None,
        parent_number: str = None
    ):
        self.paragraph_index = paragraph_index  # 所属段落索引
        self.level = level  # 层级 1-5
        self.original_text = original_text  # 原始编号文本（如"一、"、"(一)"、"1.1.1.1.1."等）
        self.number_value = number_value  # 编号数值（阿拉伯数字）
        self.full_number = full_number  # 完整编号（如"1.1"）
        self.parent_number = parent_number  # 父级编号
        self.is_correct = True  # 是否正确
        self.error_type: Optional[ErrorType] = None  # 错误类型
        self.suggested_text: Optional[str] = None  # 建议的正确编号文本

    def __repr__(self):
        return f"NumberingInfo(level={self.level}, value={self.number_value}, text='{self.original_text}', correct={self.is_correct})"


class NumberingFixer:
    """编号修正器类"""

    def __init__(self, document_handler: DocumentHandler, paragraph_types: List[ParagraphType] = None):
        """
        初始化编号修正器
        :param document_handler: 文档处理器对象
        :param paragraph_types: 段落类型列表，如果为None则自动识别
        """
        self.doc_handler = document_handler
        self.paragraph_types = paragraph_types
        self.numbering_list: List[NumberingInfo] = []  # 所有编号信息列表
        self.modifications: List[Dict[str, Any]] = []  # 修改记录

        # 各级编号的当前值（用于检测连续）
        self.current_counters = {1: 0, 2: 0, 3: 0, 4: 0, 5: 0}
        # 各级编号的父级编号值
        self.parent_counters = {1: None, 2: None, 3: None, 4: None, 5: None}

    @staticmethod
    def chinese_to_number(chinese_str: str) -> int:
        """
        中文数字转换为阿拉伯数字，支持1-99的中文数字
        :param chinese_str: 中文数字字符串（如"一"、"十"、"十一"、"二十"、"二十一"）
        :return: 阿拉伯数字
        """
        if not chinese_str:
            return 0

        # 处理特殊情况
        if chinese_str == '〇' or chinese_str == '零':
            return 0

        total = 0
        temp = 0

        for char in chinese_str:
            value = CHINESE_NUMBERS.get(char, 0)
            if value == 10:
                # 十的处理
                if temp == 0:
                    temp = 1
                total += temp * 10
                temp = 0
            elif value >= 100:
                # 处理百、千等（一般公文编号不会用到这么大）
                if temp == 0:
                    temp = 1
                total += temp * value
                temp = 0
            else:
                temp += value

        total += temp
        return total

    @staticmethod
    def number_to_chinese(number: int) -> str:
        """
        阿拉伯数字转换为中文数字，支持1-99
        :param number: 阿拉伯数字
        :return: 中文数字字符串
        """
        if number <= 0 or number > 99:
            return str(number)
        return NUMBER_TO_CHINESE.get(number, str(number))

    def extract_numbering(self, paragraph: Paragraph, para_type: ParagraphType) -> Optional[Tuple[str, int, int]]:
        """
        从段落中提取编号信息
        :param paragraph: 段落对象
        :param para_type: 段落类型
        :return: (原始编号文本, 编号值, 层级)，如果不是标题段落返回None
        """
        text = paragraph.text.lstrip()
        if not text:
            return None

        # 根据段落类型确定预期层级
        expected_level = None
        if para_type == ParagraphType.HEADING1:
            expected_level = 1
        elif para_type == ParagraphType.HEADING2:
            expected_level = 2
        elif para_type == ParagraphType.HEADING3:
            expected_level = 3
        elif para_type == ParagraphType.HEADING4:
            expected_level = 4
        else:
            # 非标题段落，尝试匹配所有模式
            for pattern, level in NUMBERING_PATTERNS:
                match = re.match(pattern, text)
                if match:
                    number_text = match.group(0)
                    number_value = self._parse_number_value(match.group(1), level)
                    return number_text, number_value, level
            return None

        # 对于已知类型的标题，使用对应的模式
        for pattern, level in NUMBERING_PATTERNS:
            if level == expected_level:
                match = re.match(pattern, text)
                if match:
                    number_text = match.group(0)
                    number_value = self._parse_number_value(match.group(1), level)
                    return number_text, number_value, level

        return None

    def _parse_number_value(self, number_str: str, level: int) -> int:
        """
        解析编号字符串为数值
        :param number_str: 编号字符串（如"一"、"1"、"1.1"）
        :param level: 层级
        :return: 数值
        """
        if level in [1, 2]:
            # 中文数字
            return self.chinese_to_number(number_str)
        elif level in [3, 4, 5]:
            # 阿拉伯数字，只取最后一部分（如"1.1"取1，"1.1.1.1.1"取最后一个1）
            parts = number_str.split('.')
            return int(parts[-1]) if parts else 0
        return 0

    def _format_number(self, number_value: int, level: int) -> str:
        """
        格式化编号为对应层级的文本格式
        :param number_value: 编号数值
        :param level: 层级
        :return: 格式化后的编号文本（如"一、"、"(一)"、"1."、"(1)"）
        """
        if level == 1:
            return f"{self.number_to_chinese(number_value)}、"
        elif level == 2:
            return f"({self.number_to_chinese(number_value)})"
        elif level == 3:
            return f"{number_value}."
        elif level == 4:
            return f"({number_value})"
        return str(number_value)

    def analyze_numbering(self) -> List[NumberingInfo]:
        """
        分析文档中的所有编号，识别错误
        :return: 编号信息列表
        """
        self.numbering_list.clear()
        self.current_counters = {1: 0, 2: 0, 3: 0, 4: 0}
        self.parent_counters = {1: None, 2: None, 3: None, 4: None}

        # 如果没有提供段落类型，先自动识别
        if self.paragraph_types is None:
            from gongwen.core.format_checker import FormatChecker
            checker = FormatChecker(self.doc_handler)
            checker.check()
            self.paragraph_types = [ParagraphType(t) for t in checker.paragraph_types]

        for i, paragraph in self.doc_handler.iter_paragraphs():
            para_type = self.paragraph_types[i]
            if para_type not in [ParagraphType.HEADING1, ParagraphType.HEADING2, ParagraphType.HEADING3, ParagraphType.HEADING4]:
                continue

            # 提取编号信息
            extraction_result = self.extract_numbering(paragraph, para_type)
            if not extraction_result:
                continue

            original_text, number_value, level = extraction_result

            # 创建编号信息对象
            info = NumberingInfo(
                paragraph_index=i,
                level=level,
                original_text=original_text,
                number_value=number_value
            )

            # 检查编号正确性
            self._check_numbering_correctness(info)

            self.numbering_list.append(info)

        return self.numbering_list

    def _check_numbering_correctness(self, info: NumberingInfo) -> None:
        """
        检查编号是否正确，设置错误信息
        :param info: 编号信息对象
        """
        level = info.level
        number_value = info.number_value

        # 重置低于当前层级的计数器
        for l in range(level + 1, 6):
            self.current_counters[l] = 0
            self.parent_counters[l] = None

        # 检查编号连续性
        expected_value = self.current_counters[level] + 1

        if level == 1:
            # 一级标题直接检查是否连续
            if number_value == expected_value:
                self.current_counters[level] = number_value
                self.parent_counters[level] = number_value
                info.is_correct = True
            else:
                info.is_correct = False
                if number_value > expected_value:
                    info.error_type = ErrorType.NUMBERING_SKIP
                elif number_value < expected_value:
                    info.error_type = ErrorType.NUMBERING_DUPLICATE
                info.suggested_text = self._format_number(expected_value, level)
                # 更新计数器为建议值
                self.current_counters[level] = expected_value
                self.parent_counters[level] = expected_value

        else:
            # 子级标题需要检查父级是否变化
            parent_level = level - 1
            current_parent = self.parent_counters[parent_level]

            if current_parent is None:
                # 父级编号不存在，层级错误
                info.is_correct = False
                info.error_type = ErrorType.NUMBERING_LEVEL_ERROR
                info.suggested_text = self._format_number(1, level)
                self.current_counters[level] = 1
                self.parent_counters[level] = 1
            else:
                # 父级存在，检查编号连续性
                if number_value == expected_value:
                    self.current_counters[level] = number_value
                    self.parent_counters[level] = number_value
                    info.is_correct = True
                else:
                    info.is_correct = False
                    if number_value > expected_value:
                        info.error_type = ErrorType.NUMBERING_SKIP
                    elif number_value < expected_value:
                        info.error_type = ErrorType.NUMBERING_DUPLICATE
                    info.suggested_text = self._format_number(expected_value, level)
                    # 更新计数器为建议值
                    self.current_counters[level] = expected_value
                    self.parent_counters[level] = expected_value

        # 检查编号格式是否正确
        expected_format = self._get_expected_format(level)
        if not info.original_text.endswith(expected_format[-1]):  # 检查后缀（如"、"、"."等）
            info.is_correct = False
            info.error_type = ErrorType.NUMBERING_FORMAT_ERROR
            info.suggested_text = info.suggested_text or self._format_number(info.number_value, level)

    @staticmethod
    def _get_expected_format(level: int) -> str:
        """获取对应层级的预期编号格式"""
        if level == 1:
            return NUMBERING_FORMAT_HEADING1
        elif level == 2:
            return NUMBERING_FORMAT_HEADING2
        elif level == 3:
            return NUMBERING_FORMAT_HEADING3
        elif level == 4:
            return NUMBERING_FORMAT_HEADING4
        elif level == 5:
            return NUMBERING_FORMAT_HEADING5
        return ""

    def fix_numbering(self, auto_fix: bool = True) -> Dict[str, Any]:
        """
        修正编号错误
        :param auto_fix: 是否自动修正，如果为False只检查不修改
        :return: 修正报告
        """
        self.modifications.clear()

        # 先分析所有编号
        self.analyze_numbering()

        # 找出所有错误的编号
        errors = [info for info in self.numbering_list if not info.is_correct]

        if not errors:
            return {
                "total_errors": 0,
                "fixed_count": 0,
                "modifications": [],
                "message": "没有发现编号错误"
            }

        if not auto_fix:
            return {
                "total_errors": len(errors),
                "fixed_count": 0,
                "modifications": [],
                "message": f"发现{len(errors)}个编号错误，未进行修正"
            }

        # 执行修正
        fixed_count = 0
        for info in errors:
            try:
                # 替换段落开头的编号
                success = self.doc_handler.replace_paragraph_start(
                    index=info.paragraph_index,
                    old_start=info.original_text,
                    new_start=info.suggested_text
                )

                if success:
                    fixed_count += 1
                    self.modifications.append({
                        "paragraph_index": info.paragraph_index,
                        "line_number": info.paragraph_index + 1,
                        "original_text": info.original_text,
                        "new_text": info.suggested_text,
                        "error_type": info.error_type.value,
                        "level": info.level
                    })
                else:
                    raise NumberingFixError(info.paragraph_index, f"无法替换编号：{info.original_text}")

            except Exception as e:
                raise NumberingFixError(info.paragraph_index, f"修正编号失败：{str(e)}") from e

        return {
            "total_errors": len(errors),
            "fixed_count": fixed_count,
            "modifications": self.modifications,
            "message": f"发现{len(errors)}个编号错误，成功修正{fixed_count}个"
        }

    @staticmethod
    def format_fix_report(report: Dict[str, Any], show_details: bool = True) -> str:
        """
        格式化修正报告为可读字符串
        :param report: 修正报告字典
        :param show_details: 是否显示详细修改信息
        :return: 格式化后的报告字符串
        """
        lines = []
        lines.append("=" * 60)
        lines.append("编号修正报告")
        lines.append("=" * 60)

        lines.append(f"发现错误数：{report['total_errors']}")
        lines.append(f"已修正数：{report['fixed_count']}")
        lines.append(f"修正结果：{report['message']}")
        lines.append("")

        if show_details and report["modifications"]:
            lines.append("详细修改记录：")
            lines.append("-" * 60)

            for mod in report["modifications"]:
                lines.append(
                    f"第{mod['line_number']}段："
                    f"'{mod['original_text']}' → '{mod['new_text']}' "
                    f"({mod['error_type']})"
                )

            lines.append("")
            lines.append("=" * 60)

        return '\n'.join(lines)
