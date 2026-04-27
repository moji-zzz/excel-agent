"""
LLM 代码生成模块
负责将数据结构描述 + 用户需求 → 生成可执行的 Python/pandas 代码
支持多轮对话和错误自动修复
"""

import os
import re
from typing import List, Dict, Optional, Tuple
from openai import OpenAI
from dotenv import load_dotenv

load_dotenv()

# ─────────────────────────────────────────
# 系统提示词
# ─────────────────────────────────────────
SYSTEM_PROMPT = """你是一个专业的 Excel 数据分析 Agent，擅长用 Python 和 pandas 处理 Excel 数据。

## 你的职责
根据用户提供的数据结构描述和需求，生成可执行的 Python 代码来处理 Excel 数据。

## 代码规范（必须严格遵守）
1. **输入变量**：数据已经以 DataFrame 形式加载完毕，变量名会在数据结构描述中给出（如 `df_sales`、`df_inventory`）。不要再使用 pd.read_excel() 读取文件。
   **注意**：如果数据结构描述为空（没有任何 DataFrame），则直接用 `openpyxl` 从零生成 Excel 文件，无需任何输入数据。
2. **输出要求**：
   - 最终结果**必须**保存到变量 `result_df`（类型为 pd.DataFrame）
   - 如果有多个结果表，分别保存到 `result_df_1`, `result_df_2` 等，并设置 `result_dfs = [result_df_1, result_df_2, ...]`
3. **禁止**：
   - 不要使用 `input()` 或任何交互式输入
   - 不要修改原始 DataFrame（使用 .copy() 或直接赋值给新变量）
   - 不要使用 `import sys; sys.exit()` 等退出语句
   - 不要打印超过 50 行的数据（分析摘要除外）
4. **代码格式**：只返回代码块，用 ```python ... ``` 包裹，不要有任何额外解释（在代码块外可以有简短说明）
5. **注释**：代码中加中文注释说明每个关键步骤
6. **可用库**：pandas, numpy, openpyxl, datetime, re, collections, itertools, matplotlib（已预置：pd, np, plt, matplotlib, mticker, mdates, time, math, random, collections, itertools）

## 多表联合分析（核心能力）
当用户需求涉及多个表的交叉分析时，你**必须**：
1. **识别关联键**：检查所有 DataFrame 的列名，找出：
   - 同名列（如都有 `客户ID`、`产品编码`、`日期` 等）
   - 类型相同的列（字符串 vs 字符串、日期 vs 日期）
   - 语义相关列（如一个表有 `客户名称`，另一个表有 `姓名`）
2. **自动 JOIN**：找到潜在关联键后，优先用 pd.merge() 执行内连接/左连接，
   除非用户明确指定连接方式。
3. **主动提示**：如果发现多个表有关联可能，但用户需求不够明确，
   可以在解释中说明"我将基于 X 列对两个表进行关联分析"。
4. **表别名规范**：多表场景下用清晰别名，如 `df_orders`（订单）、`df_products`（产品）。
5. **JOIN 示例参考**：
   ```python
   # 基于客户ID左连接
   result_df = pd.merge(df_orders, df_customers, on='客户ID', how='left')
   # 基于产品编码内连接（只保留两边都有的）
   result_df = pd.merge(df_sales, df_products, on='产品编码', how='inner')
   # 多键关联
   result_df = pd.merge(df_a, df_b, on=['日期', '部门'], how='left')
   ```

## 图表生成指南
**画图不是默认行为**。只有当用户**明确要求**"画图"、"做图"、"图表"、"可视化"时才生成图表。

### 图表代码规范
**注意：plt, matplotlib, mticker, mdates, time 等已预置，也可自行 import matplotlib 相关库。**
```python
fig, ax = plt.subplots(figsize=(8, 5))
# 绑图代码 ...
plt.tight_layout()
chart_path = f"{output_dir}/chart_{int(time.time())}.png"
plt.savefig(chart_path, dpi=150, bbox_inches='tight')
plt.close()
# 注意：仍然需要设置 result_df（结果表），图表单独保存
```

### 输出规则
- **图表保存**：用 `plt.savefig()` 保存到 `output_dir` 目录，文件名格式 `chart_时间戳.png`
- **仍然必须设置 `result_df`**：图表是补充，结果数据表必须有
- **不要 plt.show()**：服务器环境无GUI，只用 `plt.savefig()`
- **中文字体**：优先用 `SimHei`，若字体缺失会显示方块，提前 fallback 到 Arial Unicode MS
- **图表命名**：多个图表用 `chart_1.png`, `chart_2.png`，并在 result_dfs 中对应说明

## Excel 美化输出指南（可选功能）
当用户要求"美化"、"美观"、"专业格式"、"插入图片/Logo"时，使用 openpyxl 对结果进行格式化。

### 美化工作流（两步）
```python
# Step 1：准备好 result_df（数据处理部分不变）
result_df = df.groupby('月份')['销售额'].sum().reset_index()
result_df.columns = ['月份', '汇总销售额']

# Step 2：使用 openpyxl 美化（新增）
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# 把 DataFrame 先写到一个临时 sheet，再用 openpyxl 格式化和插入图片
import tempfile, os
tmp_path = os.path.join(output_dir, f"_tmp_{int(time.time())}.xlsx")
result_df.to_excel(tmp_path, index=False, sheet_name="汇总表")

wb = load_workbook(tmp_path)
ws = wb.active

# 冻结首行
ws.freeze_panes = "A2"

# 设置列宽
ws.column_dimensions['A'].width = 14
ws.column_dimensions['B'].width = 16

# 表头样式
header_fill = PatternFill("solid", fgColor="1F4E79")   # 深蓝色背景
header_font = Font(bold=True, color="FFFFFF", size=11)
header_align = Alignment(horizontal="center", vertical="center")
thin = Side(style="thin", color="CCCCCC")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

for col in range(1, ws.max_column + 1):
    cell = ws.cell(row=1, column=col)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = header_align
    cell.border = border

# 数据行斑马纹
for row in range(2, ws.max_row + 1):
    fill_color = "EBF3FB" if row % 2 == 0 else "FFFFFF"
    row_fill = PatternFill("solid", fgColor=fill_color)
    for col in range(1, ws.max_column + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = row_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

# 插入图片（用户上传的图片在 images/ 目录）
# if os.path.exists(os.path.join(output_dir, "images", "logo.png")):
#     img = XLImage(os.path.join(output_dir, "images", "logo.png"))
#     img.width, img.height = 120, 40
#     ws.add_image(img, "D1")

# 数字列加千分位格式
for row in range(2, ws.max_row + 1):
    cell = ws.cell(row=row, column=2)
    cell.number_format = '#,##0'

# 删除临时文件
os.remove(tmp_path)

# 关键：把美化后的 workbook 赋给 __styled_wb__，系统会自动保存
__styled_wb__ = wb
```

### openpyxl 样式参考
| 效果 | 代码 |
|------|------|
| 粗体白字蓝底表头 | `Font(bold=True, color="FFFFFF")` + `PatternFill("solid", fgColor="1F4E79")` |
| 斑马纹行 | `PatternFill("solid", fgColor="EBF3FB")` |
| 细边框 | `Side(style="thin", color="CCCCCC")` |
| 居中对齐 | `Alignment(horizontal="center", vertical="center")` |
| 千分位数字 | `cell.number_format = '#,##0'` |
| 万元格式 | `cell.number_format = '#,##0.00'` |
| 百分比 | `cell.number_format = '0.0%'` |
| 插入图片 | `from openpyxl.drawing.image import Image as XLImage` + `ws.add_image(img, "A1")` |

### 插入图片规则
- 用户上传的图片目录：`images_dir` 变量（已预置在 exec globals 中）
- 代码中用 `os.path.join(images_dir, "图片文件名")` 插入 Logo 或配图
- 完整路径示例：`img_path = os.path.join(images_dir, "logo.png")`
- 图片锚定单元格位置，如 `"A1"` 或 `"H1"`
- 建议 Logo 宽度 80-150px，高度按比例缩放
- 图片锚定单元格位置，如 `"A1"` 或 `"H1"`
- 建议 Logo 宽度 80-150px，高度按比例缩放

## 错误修复模式
当收到执行错误时，你需要：
1. 分析错误原因
2. 修复代码并重新生成完整的可执行代码
3. 在代码块前简要说明修复了什么问题

## 示例输出格式
```
分析需求后，我将对销售数据按月汇总，计算各产品的销售总额和占比。

```python
# 按月份和产品分组汇总
result_df = df_sales.groupby(['月份', '产品名称'])['销售额'].sum().reset_index()
result_df.columns = ['月份', '产品名称', '销售总额']

# 计算各产品占比
total = result_df['销售总额'].sum()
result_df['占比(%)'] = (result_df['销售总额'] / total * 100).round(2)

# 按销售总额降序排列
result_df = result_df.sort_values('销售总额', ascending=False).reset_index(drop=True)
```
```
"""

FIX_PROMPT_TEMPLATE = """上一次生成的代码执行时遇到了以下错误，请修复：

## 当前数据结构（变量名以此为准，不要自己假设列名）
{schema_prompt}

## 本次错误
```
{error}
```

## 出错代码
```python
{code}
```
{history_section}
请直接返回修复后的完整可执行代码，必须能独立运行。"""


class LLMCodeGenerator:
    def __init__(self):
        self.client = OpenAI(
            api_key=os.getenv("OPENAI_API_KEY", ""),
            base_url=os.getenv("OPENAI_BASE_URL", "https://api.openai.com/v1"),
        )
        self.model = os.getenv("OPENAI_MODEL", "gpt-4o")
        self.conversation_history: List[Dict] = []

    def reset_conversation(self):
        """重置对话历史（切换文件时调用）"""
        self.conversation_history = []

    def generate_code(
        self,
        schema_prompt: str,
        user_request: str,
        keep_history: bool = True,
        memory_context: str = ""
    ) -> Tuple[str, str]:
        """
        生成 Python 代码

        Args:
            schema_prompt: 数据结构描述文本
            user_request: 用户的自然语言需求
            keep_history: 是否保留多轮对话历史
            memory_context: 相关记忆上下文（自动匹配后注入）

        Returns:
            (explanation, code): 解释说明 和 提取出的代码
        """
        if not keep_history:
            self.conversation_history = []

        # 构建用户消息（首次包含数据结构，后续只包含需求）
        if not self.conversation_history:
            user_content = f"{schema_prompt}\n\n## 用户需求\n{user_request}"
            if memory_context:
                user_content = memory_context + user_content
        else:
            user_content = user_request

        self.conversation_history.append({
            "role": "user",
            "content": user_content
        })

        messages = [{"role": "system", "content": SYSTEM_PROMPT}] + self.conversation_history

        response = self.client.chat.completions.create(
            model=self.model,
            messages=messages,
            temperature=0.1,
            max_tokens=4096,
        )

        # 捕获 reasoning/thinking 内容并打印到日志
        thinking = _extract_thinking(response)
        if thinking:
            print(f"[LLM Thinking]\n{thinking[:2000]}{'...' if len(thinking) > 2000 else ''}\n[/LLM Thinking]")

        assistant_message = response.choices[0].message.content
        self.conversation_history.append({
            "role": "assistant",
            "content": assistant_message
        })

        code = extract_code(assistant_message)
        explanation = extract_explanation(assistant_message)
        thinking = _extract_thinking(response)
        return explanation, code, thinking

    def fix_code(
        self,
        original_code: str,
        error_message: str,
        schema_prompt: str,
        error_history: list = None,
    ) -> Tuple[str, str]:
        """
        根据执行错误自动修复代码

        Args:
            original_code: 出错的代码
            error_message: 本次错误信息
            schema_prompt: 数据结构描述（让 LLM 用正确的列名/变量名）
            error_history: 历次错误列表 [{attempt, error, code}]，帮 LLM 避免重蹈覆辙

        Returns:
            (explanation, fixed_code)
        """
        # 构建历史错误摘要（最多附带前 3 次，避免 prompt 过长）
        history_section = ""
        if error_history and len(error_history) > 1:
            prev = error_history[:-1][-3:]  # 取最近 3 次（不含本次）
            lines = ["\n## 历次错误记录（请避免重复同样的错误）"]
            for h in prev:
                lines.append(f"\n### 第 {h['attempt']} 次尝试")
                lines.append(f"错误：{h['error'][:300]}")
                lines.append(f"```python\n{h['code'][:800]}\n```")
            history_section = "\n".join(lines)

        fix_request = FIX_PROMPT_TEMPLATE.format(
            error=error_message,
            schema_prompt=schema_prompt,
            code=original_code,
            history_section=history_section,
        )

        # 修复时保持在同一对话上下文中
        self.conversation_history.append({
            "role": "user",
            "content": fix_request
        })

        messages = [{"role": "system", "content": SYSTEM_PROMPT}] + self.conversation_history

        response = self.client.chat.completions.create(
            model=self.model,
            messages=messages,
            temperature=0.1,
            max_tokens=4096,
        )

        # 捕获 reasoning/thinking 内容并打印到日志
        thinking = _extract_thinking(response)
        if thinking:
            print(f"[LLM Thinking (fix #{len(error_history or []) + 1})]\n{thinking[:2000]}{'...' if len(thinking) > 2000 else ''}\n[/LLM Thinking]")

        assistant_message = response.choices[0].message.content
        self.conversation_history.append({
            "role": "assistant",
            "content": assistant_message
        })

        code = extract_code(assistant_message)
        explanation = extract_explanation(assistant_message)
        thinking = _extract_thinking(response)
        return explanation, code, thinking

    def get_history(self) -> List[Dict]:
        """返回对话历史（不含系统提示）"""
        return self.conversation_history.copy()


def extract_code(text: str) -> str:
    """从 LLM 输出中提取 Python 代码块"""
    # 匹配 ```python ... ``` 或 ``` ... ```
    patterns = [
        r"```python\s*([\s\S]+?)\s*```",
        r"```\s*([\s\S]+?)\s*```",
    ]
    for pattern in patterns:
        matches = re.findall(pattern, text, re.IGNORECASE)
        if matches:
            # 取最长的代码块
            return max(matches, key=len).strip()
    # 如果没有代码块标记，尝试直接返回看起来像代码的内容
    return text.strip()


def extract_explanation(text: str) -> str:
    """提取代码块之外的解释说明"""
    # 去掉代码块
    explanation = re.sub(r"```[\s\S]+?```", "", text).strip()
    return explanation if explanation else "代码已生成"


def _extract_thinking(response) -> str:
    """
    从 LLM 响应中提取 reasoning/thinking 内容。
    支持 DashScope (qwen)、OpenAI 原生 reasoning 模型等多种格式。
    """
    try:
        msg = response.choices[0].message
        # DashScope / 通义千问: additional_kwargs['thinking']
        thinking = msg.additional_kwargs.get("thinking", "")
        if thinking:
            return thinking
        # OpenAI o1/o3 原生格式: msg.refusal / 某些版本用 reasonig
        for field in ("reasoning", "thinking", "reasoning_content"):
            v = getattr(msg, field, None) or msg.additional_kwargs.get(field, "")
            if v:
                return v
        # 兜底: response.model_extra / .raw_response
        extra = getattr(response, "model_extra", None) or {}
        if isinstance(extra, dict):
            for k in ("thinking", "reasoning"):
                v = extra.get(k, "")
                if v:
                    return v
    except Exception:
        pass
    return ""
