"""
自定义异常类
"""


class GongWenBaseException(Exception):
    """公文工具基础异常类"""
    def __init__(self, message: str, code: str = None):
        self.message = message
        self.code = code
        super().__init__(message)


class DocumentReadError(GongWenBaseException):
    """文档读取错误"""
    def __init__(self, file_path: str, message: str = None):
        self.file_path = file_path
        message = message or f"无法读取文档: {file_path}"
        super().__init__(message, code="document_read_error")


class DocumentSaveError(GongWenBaseException):
    """文档保存错误"""
    def __init__(self, file_path: str, message: str = None):
        self.file_path = file_path
        message = message or f"无法保存文档: {file_path}"
        super().__init__(message, code="document_save_error")


class UnsupportedFormatError(GongWenBaseException):
    """不支持的文件格式错误"""
    def __init__(self, file_path: str, message: str = None):
        self.file_path = file_path
        message = message or f"不支持的文件格式: {file_path}，仅支持.docx格式"
        super().__init__(message, code="unsupported_format_error")


class NumberingFixError(GongWenBaseException):
    """编号修正错误"""
    def __init__(self, paragraph_index: int, message: str = None):
        self.paragraph_index = paragraph_index
        message = message or f"修正第{paragraph_index}段编号时发生错误"
        super().__init__(message, code="numbering_fix_error")


class StyleApplyError(GongWenBaseException):
    """样式应用错误"""
    def __init__(self, style_name: str, message: str = None):
        self.style_name = style_name
        message = message or f"应用样式{style_name}时发生错误"
        super().__init__(message, code="style_apply_error")


class ConfigError(GongWenBaseException):
    """配置错误"""
    def __init__(self, config_key: str, message: str = None):
        self.config_key = config_key
        message = message or f"配置项{config_key}错误"
        super().__init__(message, code="config_error")
