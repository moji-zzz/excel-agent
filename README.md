# Excel Agent — 自然语言操作 Excel

用自然语言描述需求，AI 自动生成 Python 代码处理 Excel 数据并输出结果表。

## 功能特性

- **多文件加载**：支持同时上传多个 `.xlsx` / `.xls` / `.xlsm` / `.csv` 文件
- **智能结构分析**：自动提取列名、数据类型、样本数据，帮助 LLM 理解表结构
- **自然语言驱动**：用中文描述你的数据处理需求
- **代码生成 & 执行**：LLM 生成 pandas 代码，沙箱安全执行
- **自动错误修复**：执行失败时自动将错误反馈给 LLM，最多重试 3 次
- **多轮对话**：支持上下文连续操作（"在上一步结果基础上再筛选..."）
- **结果下载**：处理结果自动保存为 Excel，一键下载
- **动态配置**：界面右上角可配置 API Key / Base URL / 模型

## 快速开始

### 1. 安装依赖
```bash
pip install -r requirements.txt
```

### 2. 配置 API Key
```bash
# 复制示例配置
copy .env.example .env

# 编辑 .env，填入你的 OpenAI API Key
OPENAI_API_KEY=sk-xxxxxxxx
OPENAI_BASE_URL=https://api.openai.com/v1   # 或替换为兼容接口地址
OPENAI_MODEL=gpt-4o
```

### 3. 启动服务
```bash
# 方式一：直接运行
python app.py

# 方式二：Windows 双击
start.bat
```

### 4. 打开浏览器
访问 `http://localhost:5000`

## 使用流程

1. **点击"⚙ API 配置"**，填入你的 OpenAI 兼容接口配置
2. **上传 Excel 文件**（支持拖拽，支持多文件）
3. **在底部输入框描述需求**，例如：
   - "按月份汇总各销售员的销售额，并计算完成率"
   - "找出销售额超过50000的订单，按地区分组"
   - "将销售明细和员工信息按姓名合并，输出完整报表"
4. **查看结果**：代码、执行结果表格、下载按钮
5. **继续追问**：开启"多轮对话"后，可以基于上一步结果继续操作

## 项目结构

```
excel-agent/
├── app.py              # Flask 主服务 & API 路由
├── excel_reader.py     # Excel 解析 & 数据结构分析
├── llm_generator.py    # LLM 代码生成（多轮对话 + 错误修复）
├── code_executor.py    # 代码沙箱执行
├── static/
│   └── index.html      # 前端 Web UI
├── uploads/            # 上传的 Excel 文件（临时）
├── outputs/            # 生成的结果文件
├── .env.example        # 配置示例
├── requirements.txt    # Python 依赖
└── start.bat           # Windows 一键启动
```

## API 文档

| 接口 | 方法 | 说明 |
|------|------|------|
| `POST /api/session` | POST | 创建会话 |
| `POST /api/upload` | POST | 上传并解析 Excel |
| `POST /api/analyze` | POST | 自然语言 → 执行 → 结果 |
| `GET /api/history/{id}` | GET | 操作历史 |
| `GET /api/schema/{id}` | GET | 数据结构描述 |
| `GET /api/download/{id}` | GET | 下载最新结果 |
| `POST /api/config` | POST | 更新 LLM 配置 |

## 支持的模型

任何 OpenAI 兼容接口均可使用，例如：
- **OpenAI**: `gpt-4o`, `gpt-4-turbo`
- **Azure OpenAI**: 设置对应的 `base_url`
- **本地部署**: Ollama / LM Studio / vLLM（需支持 Function Call）
- **国内接口**: 通义千问、DeepSeek、GLM 等 OpenAI 兼容接口

## 示例需求

```
按月份和产品透视销售数据
找出所有空值并填充为0
合并两张表，用员工ID关联
计算每个销售员的月均业绩和排名
提取日期列中所有2024年Q2的数据
```
