# sow-requirement-extractor

从客户项目的 SOW、招标文件、技术协议或工作说明书中提炼关键技术要求，自动生成结构化的 Excel 需求评审表。

## 功能特性

- **支持多种输入格式**：`.docx`（Word）和 `.pdf` 文件
- **智能章节识别**：兼容标准编号（如 `1.2.3`）和非标准短标题（如"项目技术指标"、"交付件清单"）
- **双向过滤机制**：正向需求信号识别 + 反向非需求内容过滤，避免误收录背景介绍、付款条款等
- **多列表格智能拆分**：自动识别表格结构，保留原表头名称和列顺序
- **紧凑模式**：可将多列表格内容汇总为单列"需求描述"，减少列数的同时不丢失信息
- **模板支持**：可直接写入现有 Excel 模板，保留评审列等自定义结构
- **JSON 导出**：支持同时输出 JSON 明细文件，方便程序化复核

## 输出示例

### 通用模式

| 序号 | 需求大类 | 需求子类 | 原表列A | 原表列B | ... | 需求说明 |
|------|----------|----------|---------|---------|-----|----------|

### 紧凑模式

| 序号 | 需求大类 | 需求子类 | 需求描述 |
|------|----------|----------|----------|

## 快速开始

### 生成通用 Excel

```bash
python3 scripts/extract_sow.py \
  "/path/to/input.docx" \
  "/path/to/output.xlsx"
```

### 紧凑模式（推荐）

```bash
python3 scripts/extract_sow.py \
  "/path/to/input.docx" \
  "/path/to/output.xlsx" \
  --compact-description
```

### 写入现有模板

```bash
python3 scripts/extract_sow.py \
  "/path/to/input.docx" \
  "/path/to/output.xlsx" \
  --template "/path/to/template.xlsx" \
  --sheet "Sheet1"
```

### 同时导出 JSON

```bash
python3 scripts/extract_sow.py \
  "/path/to/input.docx" \
  "/path/to/output.xlsx" \
  --json-output "/path/to/requirements.json"
```

## 目录结构

```
sow-requirement-extractor/
├── SKILL.md                      # Skill 定义文件（WorkBuddy / Claude Code 使用）
├── README.md                     # 本文件
├── scripts/
│   └── extract_sow.py            # 主提取脚本
├── references/
│   └── extraction-rules.md       # 详细的提取规则与口径说明
└── assets/                       # 静态资源（预留）
```

## 提取范围

### 纳入

- 系统功能范围 / 模块能力 / 接口能力
- 数据范围 / 知识库 / 数据库 / 权限 / 模型
- 系统集成范围 / API / SDK / SSO / 第三方对接
- 实施要求 / 培训交接 / 运维保障
- 稳定性 / 性能 / 安全 / 合规 / 数据保护

### 排除

- 文档签署页、版本记录、目录
- 项目背景、愿景、行业趋势描述
- 付款条款、签署说明等商务内容
- 不构成明确约束的叙述性介绍

## 使用场景

- 投标阶段快速梳理客户技术要求
- 项目启动时生成需求评审基线
- 合同交付前对照 SOW 逐条验收
- 技术方案评审时对标客户原始要求

## 适用平台

本 Skill 设计用于 [WorkBuddy](https://www.codebuddy.cn) 或 Claude Code 等 AI 编程助手，也可作为独立 Python 脚本直接运行。

## 依赖

- Python 3.8+
- python-docx
- openpyxl
- pdfplumber（处理 PDF 时需要）

```bash
pip install python-docx openpyxl pdfplumber
```

## License

MIT
