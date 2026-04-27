# 公文格式排版工具

一个符合GB/T 9704-2012《党政机关公文格式》国家标准的命令行排版工具，能够自动修正Word文档中的编号错误并统一格式。

## 功能特性

- ✅ **编号智能修正**：仅修正错误编号，保持正确编号不变，支持跳号、重号、层级错误的自动修复
- ✅ **格式自动统一**：严格遵循国家标准，统一字体、字号、行间距、页边距等格式
- ✅ **格式合规检查**：生成详细的格式检查报告，标注所有不符合标准的位置
- ✅ **命令行操作**：简单易用的命令行接口，支持批量处理
- ✅ **无侵入式**：不修改文档内容，仅调整格式和编号，保持原有内容不变

## 格式标准

工具严格遵循GB/T 9704-2012国家标准，主要格式要求：

| 元素 | 格式要求 |
|------|---------|
| 公文标题 | 方正小标宋简体，二号字，居中 |
| 正文 | 仿宋-GB2312，三号字，行间距29.6磅固定值 |
| 页面设置 | A4纸，左页边距28mm，每页22行×28字 |
| 一级标题 | 黑体三号，格式为"一、" |
| 二级标题 | 楷体-GB2312三号，格式为"(一)" |
| 三级标题 | 仿宋-GB2312三号，格式为"1." |
| 四级标题 | 仿宋-GB2312三号，格式为"(1)" |
| 附件 | 正文下空一行，左空二字编排，多个附件序号对齐 |
| 成文日期 | 阿拉伯数字全称，右空4字编排 |

## 安装

```bash
# 克隆项目
git clone <repository-url>
cd gongwengeshi

# 安装依赖
pip install -r requirements.txt

# 安装工具
pip install -e .
```

## 使用方法

### 基本使用

```bash
# 完整处理：检查并修正编号，统一格式
gongwen format input.docx output.docx

# 仅检查格式，生成报告
gongwen format input.docx --check-only --report

# 仅修正编号错误
gongwen format input.docx output.docx --fix-numbering

# 仅统一格式
gongwen format input.docx output.docx --fix-format

# 显示详细处理信息
gongwen format input.docx output.docx --verbose
```

### 命令选项

```
--check-only, -c          仅检查格式，不修改文档
--fix-numbering, -n       仅修正编号错误，不修改其他格式
--fix-format, -f          仅统一格式，不修改编号
--report, -r              生成格式检查报告
--verbose, -v             显示详细处理信息
--help, -h                显示帮助信息
--version, -V             显示版本信息
```

## 示例

### 处理前
- 编号存在跳号：一、 → 三、
- 字体不统一：部分正文使用宋体，部分使用仿宋
- 行间距不一致：部分段落28磅，部分30磅

### 处理后
- 编号自动修正：一、 → 二、 → 三、
- 所有正文统一为仿宋-GB2312三号字
- 所有段落行间距统一为29.6磅固定值
- 页面设置符合国家标准

## 项目结构

```
gongwengeshi/
├── gongwen/                     # 主包目录
│   ├── cli.py                   # 命令行接口
│   ├── core/                    # 核心功能
│   │   ├── document.py          # Word文档操作封装
│   │   ├── format_checker.py    # 格式检查模块
│   │   ├── numbering_fixer.py   # 编号修正模块
│   │   └── style_unifier.py     # 格式统一模块
│   ├── models/                  # 数据模型
│   │   ├── constants.py         # 标准常量定义
│   │   ├── enums.py             # 枚举类型
│   │   └── exceptions.py        # 自定义异常
│   └── utils/                   # 工具函数
├── tests/                       # 测试用例
├── docs/                        # 文档
└── examples/                    # 示例文件
```

## 开发

```bash
# 安装开发依赖
pip install -r requirements-dev.txt

# 运行测试
pytest tests/ -v

# 生成测试覆盖率报告
pytest tests/ --cov=gongwen --cov-report=html
```

## 许可证

MIT License

## 注意事项

1. 工具仅支持.docx格式，不支持.doc格式
2. 建议在处理前备份原始文档
3. 对于非常复杂的格式，建议手动检查修正结果
