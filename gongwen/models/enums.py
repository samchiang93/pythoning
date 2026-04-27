"""
枚举类型定义
"""
from enum import Enum


class ErrorType(Enum):
    """错误类型枚举"""
    # 字体错误
    FONT_NAME_ERROR = "font_name_error"
    FONT_SIZE_ERROR = "font_size_error"
    FONT_BOLD_ERROR = "font_bold_error"

    # 段落格式错误
    LINE_SPACING_ERROR = "line_spacing_error"
    FIRST_LINE_INDENT_ERROR = "first_line_indent_error"
    ALIGNMENT_ERROR = "alignment_error"
    SPACE_BEFORE_ERROR = "space_before_error"
    SPACE_AFTER_ERROR = "space_after_error"

    # 页面设置错误
    PAGE_MARGIN_ERROR = "page_margin_error"
    PAGE_SIZE_ERROR = "page_size_error"

    # 编号错误
    NUMBERING_SKIP = "numbering_skip"  # 跳号
    NUMBERING_DUPLICATE = "numbering_duplicate"  # 重号
    NUMBERING_LEVEL_ERROR = "numbering_level_error"  # 层级错误
    NUMBERING_FORMAT_ERROR = "numbering_format_error"  # 格式错误

    # 特殊元素错误
    ATTACHMENT_FORMAT_ERROR = "attachment_format_error"
    DATE_FORMAT_ERROR = "date_format_error"
    DATE_POSITION_ERROR = "date_position_error"


class ParagraphType(Enum):
    """段落类型枚举"""
    UNKNOWN = "unknown"
    TITLE = "title"  # 主标题
    HEADING1 = "heading1"  # 一级标题
    HEADING2 = "heading2"  # 二级标题
    HEADING3 = "heading3"  # 三级标题
    HEADING4 = "heading4"  # 四级标题
    HEADING5 = "heading5"  # 五级标题
    BODY = "body"  # 正文
    ATTACHMENT = "attachment"  # 附件行
    DATE = "date"  # 成文日期
    EMPTY = "empty"  # 空行


class ProcessingMode(Enum):
    """处理模式枚举"""
    FULL = "full"  # 完整处理：检查+修正编号+统一格式
    CHECK_ONLY = "check_only"  # 仅检查
    FIX_NUMBERING_ONLY = "fix_numbering_only"  # 仅修正编号
    FIX_FORMAT_ONLY = "fix_format_only"  # 仅统一格式


class Severity(Enum):
    """错误严重程度枚举"""
    ERROR = "error"  # 必须修正的错误
    WARNING = "warning"  # 建议修正的警告
    INFO = "info"  # 信息提示
