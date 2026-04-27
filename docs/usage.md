# 使用说明

## 安装
### 环境要求
- Python 3.8 或更高版本
- 操作系统：Windows、macOS、Linux

### 安装步骤
1. 克隆或下载项目代码
2. 进入项目目录
3. 安装依赖：
   ```bash
   pip install -r requirements.txt
   ```
4. 安装工具（可选，方便全局调用）：
   ```bash
   pip install -e .
   ```

## 快速开始

### 基本使用
处理一个Word文档，自动修正编号错误并统一格式：
```bash
gongwen format input.docx output.docx
```

如果不指定输出文件，会自动生成`input_formatted.docx`：
```bash
gongwen format input.docx
```

### 常用选项

#### 仅检查格式
只检查文档是否符合标准，不做任何修改：
```bash
gongwen format input.docx --check-only
```

#### 生成详细报告
检查并生成详细的格式检查报告：
```bash
gongwen format input.docx --check-only --report --verbose
```

#### 仅修正编号
只修正文档中的编号错误，不修改其他格式：
```bash
gongwen format input.docx output.docx --fix-numbering
```

#### 仅统一格式
只统一文档的字体、行间距等格式，不修改编号：
```bash
gongwen format input.docx output.docx --fix-format
```

#### 显示详细处理过程
```bash
gongwen format input.docx output.docx --verbose
```

## 格式标准说明

本工具严格遵循GB/T 9704-2012《党政机关公文格式》国家标准，具体要求如下：

### 页面设置
- 纸张：A4（210mm × 297mm）
- 页边距：上37mm，下35mm，左28mm，右26mm
- 每页22行，每行28字

### 字体字号
| 元素 | 字体 | 字号 |
|------|------|------|
| 公文标题 | 方正小标宋简体 | 二号 |
| 一级标题 | 黑体 | 三号 |
| 二级标题 | 楷体_GB2312 | 三号 |
| 三级标题 | 仿宋_GB2312 | 三号 |
| 四级标题 | 仿宋_GB2312 | 三号 |
| 正文 | 仿宋_GB2312 | 三号 |
| 页码 | 宋体 | 四号 |

### 行间距
- 统一使用29.6磅固定行间距

### 编号规范
| 层级 | 格式 | 示例 |
|------|------|------|
| 一级标题 | 中文数字加顿号 | 一、二、三、 |
| 二级标题 | 中文数字加括号 | （一）（二）（三） |
| 三级标题 | 阿拉伯数字加圆点 | 1. 2. 3. |
| 四级标题 | 阿拉伯数字加括号 | （1）（2）（3） |

### 特殊元素
- **附件**：正文下空一行左空二字编排"附件"二字，多个附件使用阿拉伯数字标注顺序号
- **成文日期**：右空四字编排，使用阿拉伯数字将年、月、日标全

## 注意事项

1. **格式备份**：在处理重要文档前，建议先备份原始文件
2. **手动检查**：自动处理可能存在遗漏，处理完成后请务必手动检查文档格式
3. **格式支持**：目前仅支持.docx格式，不支持.doc格式
4. **字体要求**：为了保证格式正确，建议系统安装以下字体：
   - 方正小标宋简体
   - 仿宋_GB2312
   - 楷体_GB2312
   - 黑体

## 常见问题

### Q: 为什么处理后的文档字体显示不正确？
A: 可能是系统中缺少相应的字体，请确保安装了上述要求的字体。

### Q: 编号修正不正确怎么办？
A: 编号修正算法会尽量保持原有编号的正确性，对于特别复杂的编号体系，建议手动调整。可以先使用`--check-only`选项查看错误报告，确认无误后再进行修正。

### Q: 可以自定义格式标准吗？
A: 目前版本固定使用GB/T 9704-2012标准，后续版本可能会增加自定义配置功能。

### Q: 支持批量处理多个文档吗？
A: 目前命令行版本一次只能处理一个文档，批量处理可以写shell脚本循环调用。后续版本可能会增加批量处理功能。

## 开发说明

### 运行测试
```bash
# 安装开发依赖
pip install -r requirements-dev.txt

# 运行所有测试
pytest tests/ -v

# 生成覆盖率报告
pytest tests/ --cov=gongwen --cov-report=html
```

### 代码结构
```
gongwen/
├── cli.py              # 命令行接口
├── core/               # 核心功能模块
│   ├── document.py     # Word文档操作封装
│   ├── format_checker.py  # 格式检查
│   ├── numbering_fixer.py # 编号修正
│   └── style_unifier.py   # 格式统一
├── models/             # 数据模型
│   ├── constants.py    # 格式常量定义
│   ├── enums.py        # 枚举类型
│   └── exceptions.py   # 自定义异常
└── utils/              # 工具函数
```

## 许可证
MIT License
