# Office Auto Engine

自然语言驱动的Office文档自动化引擎

## 项目简介

Office Auto Engine 是一个基于自然语言处理的Office文档自动化工具，用户可以通过自然语言指令操作Excel、Word和PPT文档，无需编写代码。

## 核心特性

### 三引擎系统
- **ExcelEngine**: 支持Excel文档读取、筛选、统计、分组、图表生成等功能
- **WordEngine**: 支持Word文档读取、编辑、格式化、页眉页脚、目录生成、图片插入等功能
- **PPTEngine**: 支持PPT文档读取、幻灯片添加、样式修改、图片插入等功能

### 修正层架构
- 17个修正规则，自动修复LLM生成代码中的常见错误
- 34个回归测试，全部通过
- 让7B小模型发挥接近大模型的准确度

### 双层缓存系统
- **SchemaCache**: 文件元数据缓存（工作表、列名、章节等）
- **InstructionCache**: 指令缓存（相同指令直接复用）
- 性能提升100倍（8-16秒 → <0.1秒）

### Prompt模板系统
- 支持8种场景的智能Prompt生成
- 包含示例、约束、错误提示等

## 技术栈

- **LLM**: qwen2.5-coder:7b-instruct (via Ollama)
- **Python**: 3.8+
- **数据库**: SQLite (SchemaCache & InstructionCache)
- **Office库**: openpyxl, python-docx, python-pptx

## 性能指标

- 代码生成准确度: 约70% (原生) → 85%+ (修正后)
- 缓存响应时间: <0.1秒
- 首次响应时间: 8-16秒
- 显存占用: 6-7GB

## 快速开始

### 环境要求

```bash
# 安装依赖
pip install openpyxl python-docx python-pptx pandas ollama

# 启动Ollama服务
ollama serve

# 拉取模型
ollama pull qwen2.5-coder:7b-instruct
```

### 基本使用

```python
from instruction_parser import InstructionParser
from ollama_engine import OllamaEngine

# 初始化引擎
engine = OllamaEngine(model="qwen2.5-coder:7b-instruct")
parser = InstructionParser(engine)

# 执行自然语言指令
instruction = "读取sales_report.xlsx，统计各地区的总销售额"
result = parser.parse_instruction(instruction)
```

### 支持的指令示例

```bash
# Excel操作
"读取sales_report.xlsx，统计销售额总和"
"筛选销售额大于100万的记录"
"按地区分组统计销售额，生成柱状图"

# Word操作
"读取report.docx，在第3段后添加新内容"
"生成目录并设置页眉页脚"
"在文档开头插入logo图片"

# PPT操作
"生成一份销售报告PPT"
"在第5页插入数据图表"
"设置所有幻灯片背景色为蓝色"

# 跨引擎协作
"读取Excel数据生成图表，插入到Word文档"
"导出Excel数据到PPT表格"
```

## 项目结构

```
office_auto_engine/
├── excel_engine.py          # Excel引擎
├── word_engine.py           # Word引擎
├── ppt_engine.py            # PPT引擎
├── instruction_parser.py    # 指令解析器（核心）
├── correction_pipeline.py   # 修正层
├── ollama_engine.py         # LLM引擎
├── schema_cache.py          # 文件元数据缓存
├── instruction_cache.py     # 指令缓存
├── prompt_templates.py     # Prompt模板
├── common_utils.py          # 通用工具
├── test_corrections.py      # 修正层测试
└── README.md               # 项目说明
```

## 核心模块说明

### 1. 修正层 (correction_pipeline.py)

自动修复LLM生成代码中的错误，包括：
- 路径转义
- 引擎方法调用修正
- 数据类型修正
- API使用修正
- 条件逻辑修正

运行测试：
```bash
python test_corrections.py
```

### 2. 双层缓存系统

#### SchemaCache
- 自动提取文件结构（Excel工作表/列名、Word章节标题等）
- 文件变更自动检测（mtime + 哈希）
- 缓存命中率 >90%

#### InstructionCache
- 缓存完全相同的指令和生成的代码
- 连续成功3次后才使用缓存
- 避免模型过度依赖

### 3. Prompt模板系统

支持8种场景：
- CODE_GENERATION: 代码生成
- DOC_SUMMARY: 文档总结
- EXCEL_DATA_ANALYZE: Excel数据分析
- PPT_CONTENT_GENERATE: PPT内容生成
- 等...

## 已知问题

1. 代码生成准确性: 仍有10%复杂错误
2. 特异性指令处理: 可能照搬缓存列名
3. 简单总结任务: 未优化，使用CODE_GENERATION太重
4. 复杂多步骤指令: 一次性生成代码易出错

## 未来计划

- 高优先级: 动态Few-shot + 智能缓存增强 (准确度+20%)
- 中优先级: 传统ML辅助 (意图识别/参数提取/代码检测) (准确度+15%)
- 低优先级: 任务分解 + 用户交互优化

## 测试

```bash
# 运行修正层测试
python test_corrections.py

# 预期输出
Running 34 tests...
✓ All tests passed!
```

## 许可证

MIT License

## 作者

Office Auto Engine Team

## 致谢

- [Qwen2.5-Coder](https://github.com/QwenLM/Qwen2.5) - 提供LLM模型
- [Ollama](https://ollama.com/) - 提供本地LLM运行环境
- [openpyxl](https://openpyxl.readthedocs.io/) - Excel文件处理
- [python-docx](https://python-docx.readthedocs.io/) - Word文件处理
- [python-pptx](https://python-pptx.readthedocs.io/) - PPT文件处理
