"""
代码沙箱执行模块
安全执行 LLM 生成的 Python 代码，捕获错误并支持自动重试
"""

import os
import io
import sys
import traceback
import contextlib
import pandas as pd
import numpy as np
from typing import Dict, Any, Tuple, List, Optional
from datetime import datetime
from pathlib import Path

# openpyxl + PIL 供 LLM 生成美化 Excel（含图片插入）
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage

try:
    from PIL import Image as PILImage
except Exception:
    PILImage = None


# ── 全局美化辅助函数（供 LLM 直接调用） ──────────────────────────────────
# LLM 代码可以通过设置全局变量 __styled_wb__ 来触发美化输出
__styled_wb__: Optional[load_workbook] = None  # type: ignore


class ExecutionResult:
    """代码执行结果"""

    def __init__(self):
        self.success: bool = False
        self.output_dfs: List[pd.DataFrame] = []          # 结果 DataFrame 列表
        self.output_names: List[str] = []                  # 对应的名称
        self.stdout: str = ""                              # print 输出
        self.error: str = ""                               # 错误信息
        self.error_type: str = ""                          # 错误类型
        self.variables: Dict[str, Any] = {}               # 执行后的所有变量
        self.chart_paths: List[str] = []                   # 生成的图表图片路径列表

    def to_dict(self) -> Dict:
        return {
            "success": self.success,
            "stdout": self.stdout,
            "error": self.error,
            "error_type": self.error_type,
            "output_count": len(self.output_dfs),
            "output_names": self.output_names,
            "previews": [_df_preview(df) for df in self.output_dfs],
            "chart_paths": self.chart_paths,
        }


def execute_code(
    code: str,
    input_dfs: Dict[str, pd.DataFrame],
    output_dir: str,
    session_id: str = "default",
    images_dir: str = "",   # 用户上传图片所在目录，供 LLM 代码插入图片用
) -> ExecutionResult:
    """
    在受限环境中执行代码

    Args:
        code: 要执行的 Python 代码字符串
        input_dfs: 输入 DataFrame 字典，{变量名: DataFrame}
        output_dir: 输出文件保存目录
        session_id: 会话 ID，用于区分输出文件

    Returns:
        ExecutionResult
    """
    result = ExecutionResult()

    # 记录执行前 output_dir 中已有的图片文件集合，用于后续只收集"本次新增"的图
    _exec_start_ts = datetime.now().timestamp()
    try:
        _existing_charts = {
            f for f in os.listdir(output_dir)
            if f.lower().endswith((".png", ".jpg", ".jpeg")) and "chart" in f.lower()
        }
    except Exception:
        _existing_charts = set()

    # 构建执行环境（预导入所有常用库，禁止 exec 中的 import 语句）
    import time  # noqa: F401
    import re  # noqa: F401
    import math  # noqa: F401
    import random  # noqa: F401
    import collections  # noqa: F401
    import itertools  # noqa: F401
    import matplotlib  # noqa: F401
    import matplotlib.pyplot as plt  # noqa: F401
    import matplotlib.ticker as mticker  # noqa: F401
    import matplotlib.dates as mdates  # noqa: F401
    matplotlib.use("Agg")  # 非GUI后端，服务器环境必须
    plt.rcParams["font.sans-serif"] = ["SimHei", "Arial Unicode MS", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False

    exec_globals = {
        "pd": pd,
        "pandas": pd,
        "np": np,
        "numpy": np,
        "datetime": datetime,
        "time": time,
        "re": re,
        "math": math,
        "random": random,
        "collections": collections,
        "itertools": itertools,
        "matplotlib": matplotlib,
        "plt": plt,
        "mticker": mticker,
        "mdates": mdates,
        "output_dir": output_dir,   # LLM 生成的代码会直接使用此变量
        "images_dir": images_dir,    # 用户上传图片目录，插入图片时用 os.path.join(images_dir, "图片名")
        # ── openpyxl 美化相关 ──
        "openpyxl": __import__("openpyxl"),
        "load_workbook": load_workbook,
        "Font": Font,
        "PatternFill": PatternFill,
        "Alignment": Alignment,
        "Border": Border,
        "Side": Side,
        "get_column_letter": get_column_letter,
        "XLImage": XLImage,
        "PILImage": PILImage,
        # ── 全局美化标记：LLM 在代码中设置 __styled_wb__ = wb 即可触发美化输出 ──
        "__styled_wb__": None,
        "__builtins__": _safe_builtins(),
    }
    # 注入输入 DataFrame
    exec_globals.update(input_dfs)

    # 捕获 stdout
    stdout_capture = io.StringIO()

    try:
        with contextlib.redirect_stdout(stdout_capture):
            exec(compile(code, "<generated_code>", "exec"), exec_globals)

        result.stdout = stdout_capture.getvalue()
        result.variables = {k: v for k, v in exec_globals.items()
                            if not k.startswith("_") and k not in ("pd", "pandas", "np", "numpy", "datetime")}

        # 收集结果 DataFrame（可能含 styled_wb）
        output_dfs, output_names, styled_wb = _collect_outputs(exec_globals)

        if not output_dfs:
            result.success = False
            result.error = "代码执行完毕，但未找到结果变量 `result_df`。请确保将最终结果赋值给 `result_df`。"
            result.error_type = "NoOutputError"
            return result

        # ── 结果合理性校验 ──────────────────────────────────────────────
        # 检测"列名暗示数值，但实际数据是字符串"的情况
        # 典型 bug：groupby('月份')['销售员'].sum() → 字符串拼接，列名叫"汇总销售额"
        sanity_errors = _check_result_sanity(output_dfs, output_names)
        if sanity_errors:
            result.success = False
            result.error = "\n".join(sanity_errors)
            result.error_type = "ResultSanityError"
            result.stdout = stdout_capture.getvalue()
            return result

        # 保存到 Excel（传入 styled_wb 以便直接保存美化后的 workbook）
        saved_paths = _save_outputs(output_dfs, output_names, output_dir, session_id, styled_wb)
        result.output_dfs = output_dfs
        result.output_names = output_names
        # 只收集本次执行后新增的图表图片
        result.chart_paths = _collect_chart_paths(output_dir, session_id, _existing_charts)
        result.success = True

    except SyntaxError as e:
        result.error = f"语法错误: {e}"
        result.error_type = "SyntaxError"
        result.stdout = stdout_capture.getvalue()
    except Exception as e:
        tb = traceback.format_exc()
        result.error = _clean_traceback(tb)
        result.error_type = type(e).__name__
        result.stdout = stdout_capture.getvalue()

    return result


def _collect_outputs(exec_globals: Dict) -> Tuple[List[pd.DataFrame], List[str], Optional[Any]]:
    """
    从执行环境中收集结果。

    返回: (dfs, names, styled_wb)
    - styled_wb 非空时表示 LLM 返回了已格式化的 openpyxl.Workbook，
      后续 _save_outputs 会直接保存它，绕过裸 DataFrame 输出。
    """
    dfs = []
    names = []
    styled_wb = None

    # 优先检查 __styled_wb__（LLM 主动做了美化格式化的 workbook）
    if "__styled_wb__" in exec_globals and exec_globals["__styled_wb__"] is not None:
        styled_wb = exec_globals["__styled_wb__"]

    # 检查 result_dfs 列表
    if "result_dfs" in exec_globals and isinstance(exec_globals["result_dfs"], (list, tuple)):
        for i, df in enumerate(exec_globals["result_dfs"]):
            if isinstance(df, pd.DataFrame):
                dfs.append(df)
                names.append(f"结果表{i+1}")
        if dfs:
            return dfs, names, styled_wb

    # 检查 result_df
    if "result_df" in exec_globals and isinstance(exec_globals["result_df"], pd.DataFrame):
        dfs.append(exec_globals["result_df"])
        names.append("结果表")
        return dfs, names, styled_wb

    # 检查 result_df_1, result_df_2, ...
    i = 1
    while f"result_df_{i}" in exec_globals:
        val = exec_globals[f"result_df_{i}"]
        if isinstance(val, pd.DataFrame):
            dfs.append(val)
            names.append(f"结果表{i}")
        i += 1

    return dfs, names, styled_wb


def _collect_chart_paths(output_dir: str, session_id: str, existing_before_exec: set = None) -> List[str]:
    """
    收集本次代码执行后新生成的图表图片。
    通过对比执行前已存在的文件集合，只返回新增的图片，避免捡到历史遗留图。
    """
    if existing_before_exec is None:
        existing_before_exec = set()
    charts = []
    try:
        for f in os.listdir(output_dir):
            if f in existing_before_exec:
                continue  # 执行前已存在，跳过
            if "chart" in f.lower() and f.lower().endswith((".png", ".jpg", ".jpeg")):
                charts.append(os.path.join(output_dir, f))
    except Exception:
        pass
    return sorted(charts)


def _save_outputs(
    dfs: List[pd.DataFrame],
    names: List[str],
    output_dir: str,
    session_id: str,
    styled_wb=None,  # openpyxl.Workbook from LLM styling
) -> List[str]:
    """将结果 DataFrame 保存为 Excel 文件（可选传入 LLM 已格式化的 workbook）"""
    os.makedirs(output_dir, exist_ok=True)
    timestamp = datetime.now().strftime("%H%M%S")

    # ── LLM 已做好完整美化格式，直接保存其 workbook ──
    if styled_wb is not None:
        filename = f"result_{session_id}_{timestamp}.xlsx"
        path = os.path.join(output_dir, filename)
        try:
            styled_wb.save(path)
            return [path]
        except Exception as e:
            print(f"[_save_outputs] styled_wb 保存失败: {e}，fallback 到 DataFrame 输出")

    # ── 默认行为：DataFrame 写入 Excel ──
        filename = f"result_{session_id}_{timestamp}.xlsx"
        path = os.path.join(output_dir, filename)
        dfs[0].to_excel(path, index=False, engine="openpyxl")
        saved.append(path)
    else:
        # 多个结果写入同一个 Excel 的不同 Sheet
        filename = f"result_{session_id}_{timestamp}.xlsx"
        path = os.path.join(output_dir, filename)
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            for df, name in zip(dfs, names):
                sheet_name = name[:31]  # Excel sheet 名最多 31 字符
                df.to_excel(writer, sheet_name=sheet_name, index=False)
        saved.append(path)

    return saved


def _df_preview(df: pd.DataFrame, max_rows: int = 20, max_cols: int = 20) -> Dict:
    """生成 DataFrame 的 JSON 预览"""
    preview_df = df.head(max_rows).iloc[:, :max_cols]
    # 处理 NaN 和特殊值
    preview_df = preview_df.where(pd.notna(preview_df), None)

    def safe_val(v):
        if v is None:
            return None
        if isinstance(v, (np.integer,)):
            return int(v)
        if isinstance(v, (np.floating,)):
            return None if np.isnan(v) or np.isinf(v) else float(v)
        if isinstance(v, (np.bool_,)):
            return bool(v)
        if isinstance(v, float) and (np.isnan(v) or np.isinf(v)):
            return None
        return str(v) if not isinstance(v, (int, float, bool, type(None))) else v

    headers = [str(c) for c in preview_df.columns.tolist()]
    rows = []
    for _, row in preview_df.iterrows():
        rows.append([safe_val(v) for v in row.tolist()])

    return {
        "total_rows": len(df),
        "total_cols": len(df.columns),
        "headers": headers,
        "rows": rows,
        "truncated_rows": len(df) > max_rows,
        "truncated_cols": len(df.columns) > max_cols,
    }


def _clean_traceback(tb: str) -> str:
    """
    清理 traceback：去掉 Flask/exec 内部框架路径，保留用户代码相关行和完整错误信息。
    目标是让 LLM 看到足够的上下文来定位和修复错误。
    """
    lines = tb.strip().split("\n")
    cleaned = []
    skip_prefixes = (
        'File "C:\\', 'File "/usr/', 'File "/opt/',
        'File "c:\\',  # Windows 系统库路径
    )
    internal_markers = (
        "site-packages", "flask", "werkzeug",
        "importlib", "runpy", "threading",
    )

    for line in lines:
        stripped = line.strip()
        # 始终保留：Traceback 头、错误类型行、用户代码行
        if stripped.startswith("Traceback"):
            cleaned.append(line)
        elif '<generated_code>' in line:
            cleaned.append(line)
        elif any(marker in line.lower() for marker in internal_markers):
            continue  # 跳过框架内部帧
        else:
            cleaned.append(line)

    result = "\n".join(cleaned).strip()
    return result if result else tb


def _check_result_sanity(
    dfs: List[pd.DataFrame],
    names: List[str],
) -> List[str]:
    """
    对结果 DataFrame 做合理性校验，检测常见的静默错误。

    当前检测规则：
    1. 数值语义列（列名含"金额/额/量/率/数/价/费/利/益/成本/收入/利润"等）
       但实际数据类型是 object（字符串），且不全是 NaN。
       → 说明对错误列做了聚合（如 groupby.sum() 选到了文本列），需要重新生成代码。

    返回：错误描述列表，空列表表示通过。
    """
    # 暗示数值的列名关键词
    NUMERIC_KEYWORDS = [
        '金额', '额', '总额', '合计', '汇总',
        '数量', '件数', '笔数', '人数',
        '单价', '价格', '价',
        '利润', '毛利', '净利', '收入', '支出', '成本', '费用', '费',
        '税', '利率', '增长率', '占比', '比例', '比率',
        '工资', '薪资', '奖金', '绩效',
        '销售额', '营收', '营业额',
        'amount', 'total', 'sum', 'price', 'cost', 'revenue', 'profit',
    ]

    errors = []
    for df, name in zip(dfs, names):
        for col in df.columns:
            col_str = str(col).lower()
            # 判断列名是否含数值语义关键词
            if not any(kw in col_str for kw in [k.lower() for k in NUMERIC_KEYWORDS]):
                continue
            # 列是 object 类型（字符串）
            if df[col].dtype != object:
                continue
            # 非空值超过 50%（排除全 NaN 列）
            non_null = df[col].dropna()
            if len(non_null) == 0:
                continue
            # 检查是否确实是字符串拼接（值长度 > 10 或包含中文人名/重复短词）
            sample_vals = non_null.head(3).tolist()
            is_text_concat = any(
                isinstance(v, str) and len(str(v)) > 6
                for v in sample_vals
            )
            if is_text_concat:
                sample_display = str(sample_vals[0])[:30]
                errors.append(
                    f"ResultSanityError: 结果表「{name}」中列「{col}」列名暗示数值，"
                    f"但实际内容是字符串（示例值：{sample_display!r}）。"
                    f"这通常是因为 groupby 时选了文本列（如销售员）而不是数值列（如销售额）。"
                    f"请检查代码中列名筛选逻辑，确保聚合的是正确的数值列。"
                )
    return errors


def _safe_builtins() -> Dict:
    """
    返回受限的内置函数集合。
    策略：宁可全开也不要漏。数据在沙箱内存里，不对外界有 IO，
    漏掉任何常用函数都会导致 LLM 生成合法代码却报 NameError，
    自动修复无解（根因是沙箱限制不是代码错误），白白浪费重试次数。
    """
    import builtins
    # 黑名单：只禁用真正危险的全局副作用操作
    _forbidden = {
        "open",       # 用 os.rename/shutil.copyfile 代替文件操作
        "__builtins__",  # 禁止替换自身
    }
    # 允许所有其他内置函数和异常类型
    safe = {
        name: getattr(builtins, name)
        for name in dir(builtins)
        if name not in _forbidden
    }
    return safe
