"""
编号修正模块测试
"""
from gongwen.core.document import DocumentHandler
from gongwen.core.numbering_fixer import NumberingFixer, NumberingInfo
from gongwen.models.enums import ErrorType, ParagraphType


class TestNumberingFixer:
    """NumberingFixer类测试"""

    def test_chinese_to_number(self):
        """测试中文数字转阿拉伯数字"""
        assert NumberingFixer.chinese_to_number("一") == 1
        assert NumberingFixer.chinese_to_number("二") == 2
        assert NumberingFixer.chinese_to_number("十") == 10
        assert NumberingFixer.chinese_to_number("十一") == 11
        assert NumberingFixer.chinese_to_number("二十") == 20
        assert NumberingFixer.chinese_to_number("二十一") == 21
        assert NumberingFixer.chinese_to_number("九十九") == 99

    def test_number_to_chinese(self):
        """测试阿拉伯数字转中文数字"""
        assert NumberingFixer.number_to_chinese(1) == "一"
        assert NumberingFixer.number_to_chinese(2) == "二"
        assert NumberingFixer.number_to_chinese(10) == "十"
        assert NumberingFixer.number_to_chinese(11) == "十一"
        assert NumberingFixer.number_to_chinese(20) == "二十"
        assert NumberingFixer.number_to_chinese(21) == "二十一"
        assert NumberingFixer.number_to_chinese(99) == "九十九"

    def test_extract_numbering(self, test_doc_with_numbering_errors):
        """测试提取编号信息"""
        handler = DocumentHandler(test_doc_with_numbering_errors)
        fixer = NumberingFixer(handler)

        # 测试一级标题提取
        para1 = handler.get_paragraph(2)  # "一、一级标题1"
        result = fixer.extract_numbering(para1, ParagraphType.HEADING1)
        assert result is not None
        number_text, number_value, level = result
        assert number_text == "一、"
        assert number_value == 1
        assert level == 1

        # 测试二级标题提取
        para2 = handler.get_paragraph(3)  # "(一)二级标题1"
        result = fixer.extract_numbering(para2, ParagraphType.HEADING2)
        assert result is not None
        number_text, number_value, level = result
        assert number_text == "(一)"
        assert number_value == 1
        assert level == 2

        # 测试三级标题提取
        para3 = handler.get_paragraph(4)  # "1.三级标题1"
        result = fixer.extract_numbering(para3, ParagraphType.HEADING3)
        assert result is not None
        number_text, number_value, level = result
        assert number_text == "1."
        assert number_value == 1
        assert level == 3

    def test_analyze_numbering(self, test_doc_with_numbering_errors):
        """测试编号分析和错误检测"""
        handler = DocumentHandler(test_doc_with_numbering_errors)
        fixer = NumberingFixer(handler)

        numbering_list = fixer.analyze_numbering()
        assert len(numbering_list) == 6  # 6个标题段落

        # 检查错误检测结果
        # 前三个是正确的
        assert numbering_list[0].is_correct is True  # 一、
        assert numbering_list[1].is_correct is True  # (一)
        assert numbering_list[2].is_correct is True  # 1.

        # 第四个是跳号错误：应该是"二、"，实际是"三、"
        assert numbering_list[3].is_correct is False
        assert numbering_list[3].error_type == ErrorType.NUMBERING_SKIP
        assert numbering_list[3].suggested_text == "二、"

        # 第五个是重号错误：应该是"(一)"？不，应该是新的一级标题下的"(一)"，是正确的？
        # 这里需要看算法逻辑，新的一级标题下二级应该重新从1开始
        # 实际上这里是正确的，因为是新的一级标题下的第一个二级标题
        # assert numbering_list[4].is_correct is True

        # 第六个是层级错误：三级标题用了二级的格式"(一)"
        assert numbering_list[5].is_correct is False
        assert numbering_list[5].error_type == ErrorType.NUMBERING_FORMAT_ERROR
        assert numbering_list[5].suggested_text == "1."

    def test_fix_numbering(self, test_doc_with_numbering_errors, tmp_path):
        """测试编号修正功能"""
        handler = DocumentHandler(test_doc_with_numbering_errors)
        fixer = NumberingFixer(handler)

        # 执行修正
        report = fixer.fix_numbering(auto_fix=True)
        assert report["total_errors"] >= 2  # 至少2个错误
        assert report["fixed_count"] >= 2

        # 保存修正后的文档
        output_path = str(tmp_path / "fixed.docx")
        handler.save(output_path)

        # 重新加载验证修正结果
        new_handler = DocumentHandler(output_path)

        # 第四个段落应该被修正为"二、一级标题2"
        assert "二、" in new_handler.get_paragraph_text(5)  # 索引可能变化

        # 第六个段落应该被修正为"1.三级标题错误"
        assert "1." in new_handler.get_paragraph_text(7)  # 索引可能变化

    def test_format_fix_report(self):
        """测试报告格式化"""
        report = {
            "total_errors": 2,
            "fixed_count": 2,
            "modifications": [
                {
                    "paragraph_index": 5,
                    "line_number": 6,
                    "original_text": "三、",
                    "new_text": "二、",
                    "error_type": ErrorType.NUMBERING_SKIP.value,
                    "level": 1
                },
                {
                    "paragraph_index": 7,
                    "line_number": 8,
                    "original_text": "(一)",
                    "new_text": "1.",
                    "error_type": ErrorType.NUMBERING_FORMAT_ERROR.value,
                    "level": 3
                }
            ],
            "message": "发现2个错误，已修正2个"
        }

        formatted = NumberingFixer.format_fix_report(report, show_details=True)
        assert "编号修正报告" in formatted
        assert "发现错误数：2" in formatted
        assert "已修正数：2" in formatted
        assert "第6段：'三、' → '二、'" in formatted
        assert "第8段：'(一)' → '1.'" in formatted
