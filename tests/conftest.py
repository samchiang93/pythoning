"""
pytest配置文件
"""
import os
import sys
import tempfile
from typing import Generator
import pytest
from docx import Document

# 将项目根目录添加到Python路径
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


@pytest.fixture
def temp_docx_file() -> Generator[str, None, None]:
    """
    创建临时docx文件的fixture
    :return: 临时文件路径
    """
    with tempfile.NamedTemporaryFile(suffix='.docx', delete=False) as tmp:
        tmp_path = tmp.name

    # 创建一个简单的测试文档
    doc = Document()
    doc.add_heading('测试文档', level=0)
    doc.add_paragraph('这是第一段正文。')
    doc.add_heading('一、一级标题1', level=1)
    doc.add_paragraph('这是一级标题下的正文。')
    doc.add_heading('二、一级标题2', level=1)
    doc.add_paragraph('这是另一段正文。')
    doc.save(tmp_path)

    yield tmp_path

    # 清理临时文件
    if os.path.exists(tmp_path):
        os.unlink(tmp_path)


@pytest.fixture
def test_doc_with_numbering_errors() -> Generator[str, None, None]:
    """
    创建包含编号错误的测试文档
    :return: 临时文件路径
    """
    with tempfile.NamedTemporaryFile(suffix='.docx', delete=False) as tmp:
        tmp_path = tmp.name

    doc = Document()
    doc.add_heading('测试文档', level=0)

    # 正确的编号
    doc.add_paragraph('一、一级标题1', style='Heading 1')
    doc.add_paragraph('(一)二级标题1', style='Heading 2')
    doc.add_paragraph('1.三级标题1', style='Heading 3')

    # 跳号错误：应该是"二、"，这里写成"三、"
    doc.add_paragraph('三、一级标题2', style='Heading 1')
    # 重号错误：应该是"(一)"，这里也写成"(一)"
    doc.add_paragraph('(一)二级标题2', style='Heading 2')
    # 层级错误：应该是"1."，这里写成"(一)"
    doc.add_paragraph('(一)三级标题错误', style='Heading 3')

    doc.save(tmp_path)

    yield tmp_path

    if os.path.exists(tmp_path):
        os.unlink(tmp_path)
