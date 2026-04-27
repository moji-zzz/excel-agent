"""
Excel 读取与结构分析模块
负责解析上传的 Excel 文件，提取元数据供 LLM 理解数据结构
"""

import os
import json
import pandas as pd
import numpy as np
from pathlib import Path
from typing import Dict, List, Any, Optional, Tuple

# ── 引擎选择 ──────────────────────────────────────────────────────────────
# calamine（Rust 实现）比 openpyxl 快 5-10 倍，优先使用
try:
    import python_calamine  # noqa: F401
    _FAST_ENGINE = "calamine"
except ImportError:
    _FAST_ENGINE = "openpyxl"

# 全量读取（load_dataframes）时也用快速引擎
_LOAD_ENGINE = _FAST_ENGINE


def _safe_value(v):
    """将 pandas/numpy 特殊类型转为 JSON 可序列化的 Python 原生类型"""
    if isinstance(v, (np.integer,)):
        return int(v)
    if isinstance(v, (np.floating,)):
        if np.isnan(v) or np.isinf(v):
            return None
        return float(v)
    if isinstance(v, (np.bool_,)):
        return bool(v)
    if isinstance(v, pd.Timestamp):
        return v.isoformat()
    if isinstance(v, float) and (np.isnan(v) or np.isinf(v)):
        return None
    if pd.isna(v) if not isinstance(v, (list, dict, np.ndarray)) else False:
        return None
    return v


# 分析阶段只读前多少行来统计列信息（够 LLM 理解即可，不需要全量）
_ANALYZE_ROWS = 2000


def analyze_excel(
    file_path: str,
    sample_rows: int = 5,
    preloaded_dfs: Dict[str, pd.DataFrame] = None,
) -> Dict[str, Any]:
    """
    解析 Excel 文件，返回完整的结构描述信息。

    优化点：
    - 用 calamine 引擎（比 openpyxl 快 5-10x）
    - 分析时只读前 _ANALYZE_ROWS 行，但 row_count 单独获取真实行数
    - 支持传入已加载的 preloaded_dfs（由 upload 路由复用），避免重复读文件

    Returns:
        {
            "file_name": ...,
            "file_path": ...,
            "sheets": {
                "Sheet1": {
                    "row_count": int,
                    "col_count": int,
                    "columns": [{"name": str, "dtype": str, "null_count": int, "sample": [...]}],
                    "sample_data": [[...]],   # 前 sample_rows 行
                    "dtypes_summary": {...}
                }
            }
        }
    """
    result = {
        "file_name": Path(file_path).name,
        "file_path": file_path,
        "sheets": {}
    }

    # 用 calamine 快速获取 sheet 列表（不解析数据）
    try:
        xl = pd.ExcelFile(file_path, engine=_FAST_ENGINE)
    except Exception:
        xl = pd.ExcelFile(file_path)  # fallback

    for sheet_name in xl.sheet_names:
        try:
            # 优先复用已加载的完整 df（来自 upload 路由）
            if preloaded_dfs is not None:
                var_name = Path(file_path).stem.replace(" ", "_").replace("-", "_")
                key_single = f"df_{var_name}"
                key_multi = f"df_{var_name}__{sheet_name.replace(' ', '_')}"
                full_df = preloaded_dfs.get(key_multi) or preloaded_dfs.get(key_single)
            else:
                full_df = None

            if full_df is not None:
                real_row_count = len(full_df)
                # 分析用截断版（避免百万行时统计慢）
                analysis_df = full_df.iloc[:_ANALYZE_ROWS]
            else:
                # 没有预加载：先快速读前 N 行做分析
                try:
                    analysis_df = xl.parse(sheet_name, nrows=_ANALYZE_ROWS)
                except TypeError:
                    # 某些引擎不支持 nrows，fallback 全量读
                    analysis_df = xl.parse(sheet_name)

                # 真实行数：用 calamine 快速全量读取（只要行数，不做统计）
                try:
                    full_df_tmp = xl.parse(sheet_name)
                    real_row_count = len(full_df_tmp)
                    del full_df_tmp
                except Exception:
                    real_row_count = len(analysis_df)  # 估计值

            sheet_info = _analyze_dataframe(analysis_df, sheet_name, sample_rows)
            sheet_info["row_count"] = real_row_count  # 覆盖为真实行数
            result["sheets"][sheet_name] = sheet_info
        except Exception as e:
            result["sheets"][sheet_name] = {"error": str(e)}

    return result


def _analyze_dataframe(df: pd.DataFrame, sheet_name: str, sample_rows: int) -> Dict[str, Any]:
    """分析单个 DataFrame，返回结构描述（基于截断数据，足够快）"""
    columns_info = []
    for col in df.columns:
        col_series = df[col]
        dtype_name = str(col_series.dtype)
        # null_count 只在分析集上统计（大文件只看前 _ANALYZE_ROWS 行的情况）
        null_count = int(col_series.isna().sum())

        # 样本值（去 NaN，最多取 5 个）
        samples = [_safe_value(v) for v in col_series.dropna().head(5).tolist()]

        # 数值列额外统计
        stats = {}
        if pd.api.types.is_numeric_dtype(col_series):
            desc = col_series.describe()
            stats = {
                "min": _safe_value(desc.get("min")),
                "max": _safe_value(desc.get("max")),
                "mean": _safe_value(desc.get("mean")),
            }

        columns_info.append({
            "name": str(col),
            "dtype": dtype_name,
            "null_count": null_count,
            "sample_values": samples,
            "stats": stats
        })

    # 前 N 行数据（二维列表，标题 + 数据）
    sample_data = []
    sample_data.append([str(c) for c in df.columns.tolist()])
    for _, row in df.head(sample_rows).iterrows():
        sample_data.append([_safe_value(v) for v in row.tolist()])

    return {
        "row_count": len(df),   # 调用方会覆盖为真实行数
        "col_count": len(df.columns),
        "columns": columns_info,
        "sample_data": sample_data,
        "dtypes_summary": {str(k): int(v) for k, v in df.dtypes.value_counts().items()}
    }


def build_schema_prompt(files_info: List[Dict[str, Any]]) -> str:
    """
    将多个 Excel 文件的结构信息转化为 LLM 可读的文字描述。
    支持两种格式的列信息：
    - sheets[].columns（含完整 stats/sample_values，完整模式）
    - sheets_summary[].columns（仅含列名，摘要模式，从 index.json 恢复时使用）
    """
    lines = ["## 当前已加载的 Excel 数据源：\n"]

    for fi in files_info:
        var_name = Path(fi["file_path"]).stem.replace(" ", "_").replace("-", "_")
        lines.append(f"### 文件: `{fi['file_name']}` (变量前缀: `{var_name}`)")

        # 优先使用完整 sheets；其次使用摘要 sheets_summary
        sheets_data = fi.get("sheets") or fi.get("sheets_summary") or {}
        is_summary = "sheets" not in fi

        for sheet_name, sheet_info in sheets_data.items():
            if "error" in sheet_info:
                lines.append(f"  - Sheet `{sheet_name}`: 读取失败 - {sheet_info['error']}")
                continue

            var_full = f"{var_name}__{sheet_name.replace(' ', '_')}" if len(sheets_data) > 1 else var_name
            lines.append(f"\n#### Sheet: `{sheet_name}` → 变量名: `df_{var_full}`")
            lines.append(f"  - 行数: {sheet_info.get('row_count', 0)}，列数: {sheet_info.get('col_count', len(sheet_info.get('columns', [])))}")

            columns = sheet_info.get("columns", [])
            if not columns:
                lines.append(f"  - (列信息不可用)")
            elif is_summary:
                # 摘要模式：只显示列名
                col_names = [c.get("name", "?") for c in columns]
                lines.append(f"  - 列: {', '.join(col_names)}")
            else:
                # 完整模式：显示类型、空值、统计、样本值
                lines.append(f"  - 列信息:")
                for col in columns:
                    stat_str = ""
                    if col.get("stats"):
                        s = col["stats"]
                        stat_str = f" [min={s.get('min')}, max={s.get('max')}, mean={s.get('mean'):.2f}]" if all(v is not None for v in s.values()) else ""
                    lines.append(f"    * `{col['name']}` (类型: {col.get('dtype','?')}, 空值: {col.get('null_count', 0)}{stat_str})")
                    if col.get("sample_values"):
                        lines.append(f"      样本值: {col['sample_values']}")

                # 前几行数据（仅完整模式有）
                if sheet_info.get("sample_data") and len(sheet_info["sample_data"]) > 1:
                    lines.append(f"  - 前 {len(sheet_info['sample_data'])-1} 行预览:")
                    header = sheet_info["sample_data"][0]
                    lines.append(f"    | {' | '.join(str(h) for h in header)} |")
                    for row in sheet_info["sample_data"][1:]:
                        lines.append(f"    | {' | '.join(str(v) for v in row)} |")
        lines.append("")

    # ── 汇总：所有表的列清单（方便 LLM 识别潜在 JOIN 键）──
    all_cols = []
    for fi in files_info:
        sheets_data = fi.get("sheets") or fi.get("sheets_summary") or {}
        for sheet_name, sinfo in sheets_data.items():
            if "error" in sinfo:
                continue
            prefix = f"{fi['file_name']}/{sheet_name}"
            for col in sinfo.get("columns", []):
                dtype = col.get("dtype", "?") if "dtype" in col else ""
                name = col.get("name", "?")
                all_cols.append(f"  [{prefix}] {name}" + (f" ({dtype})" if dtype else ""))
    if len(files_info) > 1 and all_cols:
        lines.append("## 🔗 潜在关联键速查（同名或同类型列可能是 JOIN 依据）\n")
        lines.extend(all_cols)

    return "\n".join(lines)


def load_dataframes(
    files_info: List[Dict[str, Any]],
    preloaded: Dict[str, pd.DataFrame] = None,
) -> Dict[str, pd.DataFrame]:
    """
    按照 build_schema_prompt 中的命名规则，加载所有 DataFrame。
    返回 {变量名: DataFrame} 字典，供代码执行时注入。

    优化：
    - 使用 calamine 引擎（比 openpyxl 快 5-10x）
    - 支持 preloaded 参数：上传时已读过的 df 直接复用，不重复读文件

    兼容两种格式：
    - 完整的 "sheets"（首次上传）
    - 从 index.json 恢复的 "sheets_summary"（服务重启后）
    """
    dfs = {}
    for fi in files_info:
        file_path = fi.get("file_path", "")
        if not file_path or not Path(file_path).exists():
            continue
        var_name = Path(file_path).stem.replace(" ", "_").replace("-", "_")
        # 兼容两种格式：完整的 "sheets" 或从磁盘恢复的 "sheets_summary"
        sheets_meta = fi.get("sheets") or fi.get("sheets_summary") or {}
        sheet_count = len(sheets_meta)

        # ── 优先从 preloaded 复用，避免重复读文件 ──
        if preloaded:
            found_any = False
            for sheet_name in (sheets_meta.keys() or [""]):
                if sheet_count > 1:
                    key = f"df_{var_name}__{sheet_name.replace(' ', '_')}"
                else:
                    key = f"df_{var_name}"
                if key in preloaded:
                    dfs[key] = preloaded[key]
                    found_any = True
            if found_any:
                continue

        # ── 用快速引擎从磁盘读取 ──
        try:
            try:
                xl = pd.ExcelFile(file_path, engine=_LOAD_ENGINE)
            except Exception:
                xl = pd.ExcelFile(file_path)  # fallback to default
        except Exception as e:
            print(f"[load_dataframes] 无法打开文件 {file_path}: {e}")
            continue

        for sheet_name in xl.sheet_names:
            try:
                df = xl.parse(sheet_name)
                if sheet_count > 1:
                    key = f"df_{var_name}__{sheet_name.replace(' ', '_')}"
                else:
                    key = f"df_{var_name}"
                dfs[key] = df
            except Exception as e:
                print(f"[load_dataframes] 解析 sheet '{sheet_name}' 失败: {e}")
    return dfs
