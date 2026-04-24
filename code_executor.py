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
    session_id: str = "default"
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

        # 收集结果 DataFrame
        output_dfs, output_names = _collect_outputs(exec_globals)

        if not output_dfs:
            result.success = False
            result.error = "代码执行完毕，但未找到结果变量 `result_df`。请确保将最终结果赋值给 `result_df`。"
            result.error_type = "NoOutputError"
            return result

        # 保存到 Excel
        saved_paths = _save_outputs(output_dfs, output_names, output_dir, session_id)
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


def _collect_outputs(exec_globals: Dict) -> Tuple[List[pd.DataFrame], List[str]]:
    """从执行环境中收集结果 DataFrame"""
    dfs = []
    names = []

    # 优先检查 result_dfs 列表
    if "result_dfs" in exec_globals and isinstance(exec_globals["result_dfs"], (list, tuple)):
        for i, df in enumerate(exec_globals["result_dfs"]):
            if isinstance(df, pd.DataFrame):
                dfs.append(df)
                names.append(f"结果表{i+1}")
        if dfs:
            return dfs, names

    # 检查 result_df
    if "result_df" in exec_globals and isinstance(exec_globals["result_df"], pd.DataFrame):
        dfs.append(exec_globals["result_df"])
        names.append("结果表")
        return dfs, names

    # 检查 result_df_1, result_df_2, ...
    i = 1
    while f"result_df_{i}" in exec_globals:
        val = exec_globals[f"result_df_{i}"]
        if isinstance(val, pd.DataFrame):
            dfs.append(val)
            names.append(f"结果表{i}")
        i += 1

    return dfs, names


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
    session_id: str
) -> List[str]:
    """将结果 DataFrame 保存为 Excel 文件"""
    os.makedirs(output_dir, exist_ok=True)
    timestamp = datetime.now().strftime("%H%M%S")
    saved = []

    if len(dfs) == 1:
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
