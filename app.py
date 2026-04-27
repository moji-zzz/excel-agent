"""
Excel Agent 主服务 - Flask Web API
"""

import os
import uuid
import json
import shutil
from pathlib import Path
from datetime import datetime
from typing import Dict, List

from flask import Flask, request, jsonify, send_file, send_from_directory
from flask_cors import CORS
from werkzeug.utils import secure_filename
from dotenv import load_dotenv

from excel_reader import analyze_excel, build_schema_prompt, load_dataframes
from llm_generator import LLMCodeGenerator
from code_executor import execute_code
import memory as mem_module

load_dotenv()

app = Flask(__name__, static_folder="static")
CORS(app)

# ─────────────────────────────────────────
# 配置
# ─────────────────────────────────────────
BASE_DIR = Path(__file__).parent
UPLOAD_DIR = BASE_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "outputs"
UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)

ALLOWED_EXTENSIONS = {".xlsx", ".xls", ".xlsm", ".csv"}
MAX_FILE_SIZE = int(os.getenv("MAX_FILE_SIZE_MB", "50")) * 1024 * 1024
MAX_RETRY = int(os.getenv("MAX_RETRY_TIMES", "5"))

# 内存中的会话存储（生产环境可替换为 Redis）
sessions: Dict[str, Dict] = {}

# ─────────────────────────────────────────
# 会话持久化存储
# ─────────────────────────────────────────
SESSIONS_DIR = BASE_DIR / "sessions"
SESSIONS_DIR.mkdir(exist_ok=True)
SESSION_INDEX_FILE = SESSIONS_DIR / "index.json"


def _load_session_index() -> Dict[str, Dict]:
    """从磁盘加载会话索引"""
    if SESSION_INDEX_FILE.exists():
        try:
            return json.loads(SESSION_INDEX_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {}


def _save_session_index(idx: Dict[str, Dict]) -> None:
    """保存会话索引到磁盘"""
    SESSION_INDEX_FILE.write_text(json.dumps(idx, ensure_ascii=False, indent=2), encoding="utf-8")


def _save_session_meta(session_id: str) -> None:
    """保存单个会话的元数据到磁盘"""
    s = sessions.get(session_id)
    if not s:
        return
    # 持久化 files_info 的 sheet 信息（不含样本数据）
    files_info_summary = []
    for fi in s.get("files_info", []):
        sheets_summary = {}
        if "sheets" in fi:
            for sheet_name, sinfo in fi["sheets"].items():
                sheets_summary[sheet_name] = {
                    "columns": sinfo.get("columns", []),
                    "row_count": sinfo.get("row_count", 0),
                }
        files_info_summary.append({
            "file_name": fi.get("file_name", ""),
            "file_path": fi.get("file_path", ""),
            "sheets_summary": sheets_summary,
        })
    meta = {
        "id": s["id"],
        "name": s.get("name", "新会话"),
        "created_at": s.get("created_at"),
        "updated_at": datetime.now().isoformat(),
        "history_count": len(s.get("history", [])),
        "files": [f["file_name"] for f in s.get("files_info", [])],
        "schema_prompt": s.get("schema_prompt", ""),
        "files_info": files_info_summary,
    }
    idx = _load_session_index()
    idx[session_id] = meta
    _save_session_index(idx)
    # 同时保存完整历史
    _save_session_history(session_id, s.get("history", []))


def _delete_session_files(session_id: str) -> None:
    """删除会话相关的所有文件"""
    # 删除上传文件
    for f in UPLOAD_DIR.glob(f"{session_id}_*"):
        try:
            f.unlink()
        except Exception:
            pass
    # 删除输出文件
    for f in OUTPUT_DIR.glob(f"result_{session_id}_*"):
        try:
            f.unlink()
        except Exception:
            pass
    # 删除历史记录文件
    try:
        hf = _session_history_file(session_id)
        if hf.exists():
            hf.unlink()
    except Exception:
        pass


def _session_history_file(session_id: str) -> Path:
    return SESSIONS_DIR / f"{session_id}.history.json"


def _save_session_history(session_id: str, history: List[Dict]) -> None:
    """把历史记录完整持久化到磁盘"""
    try:
        _session_history_file(session_id).write_text(
            json.dumps(history, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    except Exception:
        pass


def _load_session_history(session_id: str) -> List[Dict]:
    """从磁盘加载历史记录"""
    f = _session_history_file(session_id)
    if f.exists():
        try:
            return json.loads(f.read_text(encoding="utf-8"))
        except Exception:
            pass
    return []


def _reload_dfs_from_disk(session: Dict) -> None:
    """从磁盘重新加载 DataFrames 到内存会话（服务重启后恢复）"""
    import pandas as pd
    session["input_dfs"] = {}
    print(f"[reload] session={session['id']}, files_info count={len(session.get('files_info', []))}")

    # 如果 files_info 为空，从 sessions 目录下的上传文件重建
    if not session.get("files_info"):
        rebuilt = []
        for fp in UPLOAD_DIR.glob(f"{session['id']}_*"):
            if fp.exists():
                try:
                    from excel_reader import analyze_excel as _ae
                    rebuilt.append(_ae(str(fp)))
                except Exception:
                    pass
        if rebuilt:
            session["files_info"] = rebuilt
            # 重建 schema_prompt
            if rebuilt:
                session["schema_prompt"] = build_schema_prompt(rebuilt)

    for fi in session.get("files_info", []):
        file_path = Path(fi["file_path"])
        if not file_path.exists():
            continue
        ext = file_path.suffix.lower()
        if ext == ".csv":
            df = pd.read_csv(str(file_path), low_memory=False)
            key = f"df_{file_path.stem.replace(' ', '_').replace('-', '_')}"
            session["input_dfs"][key] = df
        else:
            from excel_reader import load_dataframes
            try:
                dfs = load_dataframes([fi])
                print(f"[reload] load_dataframes returned keys: {list(dfs.keys())}")
                session["input_dfs"].update(dfs)
            except Exception as e:
                print(f"[reload] load_dataframes ERROR: {type(e).__name__}: {e}")


def new_session(name: str = "") -> Dict:
    idx = _load_session_index()
    if not name:
        # 自动生成会话名
        existing = [m.get("name", "") for m in idx.values()]
        counter = 1
        name = "新会话"
        while name in existing or any(e.startswith(name) for e in existing):
            counter += 1
            name = f"新会话 {counter}"
    return {
        "id": str(uuid.uuid4())[:8],
        "name": name,
        "files_info": [],        # 已分析的文件结构信息
        "input_dfs": {},         # 加载的 DataFrame 字典
        "schema_prompt": "",     # 数据结构描述文本
        "generator": LLMCodeGenerator(),
        "history": [],           # 操作历史 [{request, code, explanation, result}]
        "created_at": datetime.now().isoformat(),
    }


# 启动时：从磁盘恢复所有会话
_index = _load_session_index()
for sid, meta in _index.items():
    if sid not in sessions:
        s = new_session()
        s["id"] = sid
        s["name"] = meta.get("name", "会话")
        s["created_at"] = meta.get("created_at")
        s["history"] = _load_session_history(sid)  # 恢复历史
        # 恢复 files_info（含 sheet 信息）和 schema_prompt
        s["files_info"] = meta.get("files_info", [])
        s["schema_prompt"] = meta.get("schema_prompt", "")
        sessions[sid] = s
        _reload_dfs_from_disk(s)
print(f"[SessionStore] Loaded {len(sessions)} sessions from disk.")


# ─────────────────────────────────────────
# 路由
# ─────────────────────────────────────────

@app.route("/")
def index():
    return send_from_directory("static", "index.html")


@app.route("/api/session", methods=["POST"])
def create_session():
    """创建新会话"""
    s = new_session()
    sessions[s["id"]] = s
    _save_session_meta(s["id"])
    return jsonify({"session_id": s["id"], "name": s["name"]})


@app.route("/api/config", methods=["POST"])
def update_config():
    """动态更新 LLM 配置（从前端传入，不影响 .env 文件）"""
    data = request.get_json() or {}
    import openai as _openai_mod
    if data.get("api_key"):
        os.environ["OPENAI_API_KEY"] = data["api_key"]
    if data.get("base_url"):
        os.environ["OPENAI_BASE_URL"] = data["base_url"]
    if data.get("model"):
        os.environ["OPENAI_MODEL"] = data["model"]
    # 更新所有现有会话的 generator
    for s in sessions.values():
        gen: LLMCodeGenerator = s["generator"]
        gen.client = gen.client.__class__(
            api_key=os.getenv("OPENAI_API_KEY", ""),
            base_url=os.getenv("OPENAI_BASE_URL", "https://api.openai.com/v1"),
        )
        gen.model = os.getenv("OPENAI_MODEL", "gpt-4o")
    return jsonify({"status": "ok"})


@app.route("/api/session/<session_id>", methods=["GET"])
def get_session(session_id: str):
    """获取会话信息"""
    s = sessions.get(session_id)
    if not s:
        return jsonify({"error": "会话不存在"}), 404
    # 从磁盘读取 files_info，保证与最新状态一致
    idx = _load_session_index()
    disk_meta = idx.get(session_id, {})
    disk_files_info = disk_meta.get("files_info", [])
    disk_files = [f["file_name"] for f in disk_files_info]
    # 同步到内存
    s["files_info"] = disk_files_info
    s["schema_prompt"] = disk_meta.get("schema_prompt", "")
    return jsonify({
        "session_id": s["id"],
        "name": s.get("name", "会话"),
        "files": disk_files,
        "history_count": len(s["history"]),
        "schema_preview": s["schema_prompt"][:500] + "..." if len(s["schema_prompt"]) > 500 else s["schema_prompt"]
    })


@app.route("/api/sessions", methods=["GET"])
def list_sessions():
    """列出所有会话（摘要）"""
    idx = _load_session_index()
    # 合并内存中会话的实时状态
    result = []
    for sid, meta in idx.items():
        s = sessions.get(sid)
        result.append({
            "id": sid,
            "name": meta.get("name", "会话"),
            "created_at": meta.get("created_at"),
            "updated_at": meta.get("updated_at"),
            "history_count": meta.get("history_count", 0),
            "files": meta.get("files", []),
            "is_active": sid == getattr(get_session, "_current", None),
        })
    # 按 updated_at 倒序
    result.sort(key=lambda x: x.get("updated_at") or "", reverse=True)
    return jsonify({"sessions": result})


@app.route("/api/session/<session_id>/rename", methods=["POST"])
def rename_session(session_id: str):
    """重命名会话"""
    data = request.get_json() or {}
    new_name = (data.get("name") or "").strip()
    if not new_name:
        return jsonify({"error": "名称不能为空"}), 400

    s = sessions.get(session_id)
    if not s:
        return jsonify({"error": "会话不存在"}), 404

    s["name"] = new_name
    _save_session_meta(session_id)
    return jsonify({"status": "ok", "name": new_name})


@app.route("/api/session/<session_id>/reload", methods=["POST"])
def reload_session_dataframes(session_id: str):
    """重新从磁盘加载 DataFrames（切换会话时确保数据隔离）"""
    s = sessions.get(session_id)
    if not s:
        return jsonify({"error": "会话不存在"}), 404
    _reload_dfs_from_disk(s)

    # 从 index.json 读取 files_info（权威来源，避免内存状态不一致）
    idx = _load_session_index()
    disk_meta = idx.get(session_id, {})
    files_info = disk_meta.get("files_info", [])
    schema = disk_meta.get("schema_prompt", "")

    # 同时更新内存中的 files_info 和 schema_prompt（与磁盘保持同步）
    s["files_info"] = files_info
    s["schema_prompt"] = schema

    return jsonify({
        "status": "ok",
        "dataframe_vars": list(s["input_dfs"].keys()),
        "files_info": files_info,
        "schema": schema,
    })


@app.route("/api/session/<session_id>", methods=["DELETE"])
def delete_session(session_id: str):
    """删除会话（文件和记录）"""
    if session_id not in sessions:
        return jsonify({"error": "会话不存在"}), 404

    _delete_session_files(session_id)
    del sessions[session_id]

    idx = _load_session_index()
    idx.pop(session_id, None)
    _save_session_index(idx)

    return jsonify({"status": "ok", "deleted": session_id})


@app.route("/api/upload", methods=["POST"])
def upload_files():
    """上传 Excel 文件并解析结构"""
    session_id = request.form.get("session_id")
    reset = request.form.get("reset", "false").lower() == "true"

    # 获取或创建会话
    if session_id and session_id in sessions:
        s = sessions[session_id]
        if reset:
            s["files_info"] = []
            s["input_dfs"] = {}
            s["schema_prompt"] = ""
            s["generator"].reset_conversation()
            s["history"] = []
    else:
        s = new_session()
        sessions[s["id"]] = s
        session_id = s["id"]

    files = request.files.getlist("files")
    if not files:
        return jsonify({"error": "没有上传文件"}), 400

    uploaded = []
    errors = []

    for file in files:
        if not file.filename:
            continue

        ext = Path(file.filename).suffix.lower()
        if ext not in ALLOWED_EXTENSIONS:
            errors.append(f"{file.filename}: 不支持的文件格式（支持 xlsx/xls/xlsm/csv）")
            continue

        # 保存文件
        safe_name = secure_filename(file.filename)
        save_path = UPLOAD_DIR / f"{session_id}_{safe_name}"
        file.save(str(save_path))

        # 解析结构
        try:
            if ext == ".csv":
                import pandas as pd
                # CSV：指定低内存模式，加快大文件读取
                df = pd.read_csv(str(save_path), low_memory=False)
                # 将 CSV 包装成 Excel-like 结构
                from excel_reader import _analyze_dataframe
                sheet_info = _analyze_dataframe(df, "Sheet1", 5)
                fi = {
                    "file_name": file.filename,
                    "file_path": str(save_path),
                    "sheets": {"Sheet1": sheet_info}
                }
                s["input_dfs"][f"df_{Path(file.filename).stem.replace(' ', '_').replace('-', '_')}"] = df
            else:
                # Excel：先用快速引擎全量加载 DataFrame（只读一次磁盘）
                new_dfs = load_dataframes([{
                    "file_path": str(save_path),
                    "file_name": file.filename,
                    "sheets_summary": {},   # 空摘要，触发从文件读取所有 sheet
                }])
                # 把已加载的 df 传给 analyze_excel，复用数据，不再重复读文件
                fi = analyze_excel(str(save_path), preloaded_dfs=new_dfs)
                s["input_dfs"].update(new_dfs)

            s["files_info"].append(fi)
            uploaded.append(fi["file_name"])
        except Exception as e:
            errors.append(f"{file.filename}: 解析失败 - {str(e)}")

    # 重建 schema prompt
    if s["files_info"]:
        s["schema_prompt"] = build_schema_prompt(s["files_info"])

    # 持久化会话元数据
    _save_session_meta(session_id)

    return jsonify({
        "session_id": session_id,
        "uploaded": uploaded,
        "errors": errors,
        "schema_preview": s["schema_prompt"][:1000] + "..." if len(s["schema_prompt"]) > 1000 else s["schema_prompt"],
        "dataframe_vars": list(s["input_dfs"].keys()),
    })


# ─────────────────────────────────────────────────────────────────────────────
# 图片上传（供 LLM 生成美化报表时引用）
# 图片保存在 uploads/images/{session_id}/ 下，LLM 代码通过 output_dir/images/ 访问
# ─────────────────────────────────────────────────────────────────────────────
@app.route("/api/upload/image", methods=["POST"])
def upload_image():
    if "file" not in request.files and "image" not in request.files:
        return jsonify({"success": False, "error": "未找到文件字段"}), 400

    file = request.files.get("file") or request.files.get("image")
    if not file or file.filename == "":
        return jsonify({"success": False, "error": "未选择文件"}), 400

    session_id = request.form.get("session_id", "").strip()
    if not session_id:
        return jsonify({"success": False, "error": "缺少 session_id"}), 400

    # 校验会话存在
    if session_id not in sessions:
        return jsonify({"success": False, "error": "会话不存在"}), 404

    # 创建图片目录
    img_dir = os.path.join(UPLOAD_DIR, "images", session_id)
    os.makedirs(img_dir, exist_ok=True)

    # 保存图片（防覆盖：加时间戳前缀）
    filename = f"{int(datetime.now().timestamp() * 1000)}_{file.filename}"
    filepath = os.path.join(img_dir, filename)
    file.save(filepath)

    return jsonify({
        "success": True,
        "filename": filename,
        "url": f"/api/image/{session_id}/{filename}",
    })


@app.route("/api/image/<session_id>/<filename>")
def serve_image(session_id, filename):
    """提供已上传图片的访问"""
    img_dir = os.path.join(UPLOAD_DIR, "images", session_id)
    filepath = os.path.join(img_dir, filename)
    if not os.path.exists(filepath):
        return "Not found", 404
    return send_file(filepath)


# ─────────────────────────────────────────────────────────────────────────────
@app.route("/api/analyze", methods=["POST"])
def analyze():
    """
    自然语言需求 → 生成代码 → 执行 → 返回结果
    支持自动重试（最多 MAX_RETRY 次）
    """
    data = request.get_json()
    session_id = data.get("session_id")
    user_request = data.get("request", "").strip()
    keep_history = data.get("keep_history", True)
    auto_fix = data.get("auto_fix", True)

    if not session_id or session_id not in sessions:
        return jsonify({"error": "无效的会话 ID，请先上传文件"}), 400

    s = sessions[session_id]
    # 每次分析前确保 DataFrames 已加载（安全垫，防止服务器重启后 input_dfs 丢失）
    _reload_dfs_from_disk(s)
    print(f"[analyze] session={session_id}, input_dfs keys={list(s['input_dfs'].keys())}")

    # ── Step 0: 记忆命令拦截 ──
    cmd, args = mem_module.parse_command(user_request)
    if cmd == mem_module.MemoryCommand.SAVE:
        pattern, content = args
        entry = mem_module.add_memory(pattern=pattern, content=content)
        return jsonify({
            "success": True,
            "is_memory_command": True,
            "message": f"✅ 记忆已保存 [#{entry.id}]\n"
                        f"  pattern: {entry.pattern}\n"
                        f"  内容: {entry.content}",
            "entry": entry.to_dict(),
        })

    if cmd == mem_module.MemoryCommand.LIST:
        entries = mem_module.list_memories()
        return jsonify({
            "success": True,
            "is_memory_command": True,
            "message": mem_module.format_memory_list(entries),
            "entries": [e.to_dict() for e in entries],
        })

    if cmd == mem_module.MemoryCommand.DELETE:
        entry_id, = args
        ok = mem_module.remove_memory(entry_id)
        if ok:
            return jsonify({
                "success": True,
                "is_memory_command": True,
                "message": f"✅ 记忆 #{entry_id} 已删除",
            })
        return jsonify({
            "success": False,
            "is_memory_command": True,
            "error": f"未找到记忆 #{entry_id}",
        }), 404

    if cmd == mem_module.MemoryCommand.SEARCH:
        keyword, = args
        entries = mem_module.search_memories(keyword)
        return jsonify({
            "success": True,
            "is_memory_command": True,
            "message": mem_module.format_memory_list(entries),
            "entries": [e.to_dict() for e in entries],
        })

    # ── 正常数据分析流程 ──
    # 无文件时也允许请求（如"生成测试Excel"），此时传给 LLM 的 schema 为空
    # LLM 会用 openpyxl 直接生成文件，不依赖任何 DataFrame
    if not user_request:
        return jsonify({"error": "请输入数据处理需求"}), 400

    # ── Step 0.5: 自动注入相关记忆 ──
    memory_context = mem_module.build_memory_context(user_request)

    generator: LLMCodeGenerator = s["generator"]

    # ── Step 1: 生成代码 ──
    try:
        explanation, code, thinking = generator.generate_code(
            schema_prompt=s["schema_prompt"],
            user_request=user_request,
            keep_history=keep_history,
            memory_context=memory_context,
        )
    except Exception as e:
        return jsonify({"error": f"LLM 调用失败: {str(e)}"}), 500

    if not code:
        return jsonify({"error": "LLM 未生成有效代码，请重试或换一种描述方式"}), 500

    # ── Step 2: 执行代码（带自动修复重试）──
    exec_result = None
    attempts = []
    current_code = code
    current_explanation = explanation
    current_thinking = thinking or ""
    # 累积所有尝试的错误，供 LLM 修复时参考
    error_history: list = []

    for attempt in range(MAX_RETRY):
        exec_result = execute_code(
            code=current_code,
            input_dfs=s["input_dfs"].copy(),
            output_dir=str(OUTPUT_DIR),
            session_id=s["id"],
            images_dir=str(UPLOAD_DIR / "images" / s["id"]),
        )

        attempts.append({
            "attempt": attempt + 1,
            "code": current_code,
            "explanation": current_explanation,
            "success": exec_result.success,
            "error": exec_result.error,
        })

        if exec_result.success:
            break

        # 记录本次错误
        error_history.append({
            "attempt": attempt + 1,
            "error": exec_result.error,
            "code": current_code,
        })

        # 最后一次尝试失败，不再修复
        if not auto_fix or attempt == MAX_RETRY - 1:
            break

        # 自动修复：把错误历史一并传给 LLM
        try:
            current_explanation, current_code, fix_thinking = generator.fix_code(
                original_code=current_code,
                error_message=exec_result.error,
                schema_prompt=s["schema_prompt"],
                error_history=error_history,
            )
            if fix_thinking:
                current_thinking += f"\n\n--- 第 {attempt + 1} 次修复思考 ---\n{fix_thinking}"
        except Exception:
            break

    # ── Step 3: 保存历史 ──
    history_entry = {
        "request": user_request,
        "attempts": attempts,
        "final_code": current_code,
        "final_explanation": current_explanation,
        "success": exec_result.success if exec_result else False,
        "timestamp": datetime.now().isoformat(),
    }
    if exec_result and exec_result.success:
        history_entry["result"] = exec_result.to_dict()
    s["history"].append(history_entry)

    # ── Step 4: 构建响应 ──
    if exec_result and exec_result.success:
        result_data = exec_result.to_dict()
        # 查找最新的输出文件
        output_files = _find_latest_outputs(str(OUTPUT_DIR), s["id"])
        result_data["output_files"] = output_files
        # 图表图片
        result_data["chart_paths"] = exec_result.chart_paths

        # 持久化会话元数据
        _save_session_meta(session_id)

        return jsonify({
            "success": True,
            "explanation": current_explanation,
            "code": current_code,
            "thinking": current_thinking,
            "result": result_data,
            "attempt_count": len(attempts),
            "stdout": exec_result.stdout,
        })
    else:
        # 也保存（即使失败，历史也要保留）
        _save_session_meta(session_id)
        return jsonify({
            "success": False,
            "explanation": current_explanation,
            "code": current_code,
            "thinking": current_thinking,
            "error": exec_result.error if exec_result else "未知错误",
            "attempt_count": len(attempts),
            "stdout": exec_result.stdout if exec_result else "",
        }), 422


@app.route("/api/history/<session_id>", methods=["GET"])
def get_history(session_id: str):
    """获取会话操作历史"""
    s = sessions.get(session_id)
    if not s:
        return jsonify({"error": "会话不存在"}), 404

    history = []
    for h in s["history"]:
        entry = {
            "request": h["request"],
            "success": h["success"],
            "code": h["final_code"],
            "explanation": h["final_explanation"],
            "timestamp": h["timestamp"],
            "attempt_count": len(h.get("attempts", [])),
        }
        # 带上结果预览（成功时才有）
        if h.get("result") and h["success"]:
            r = h["result"]
            entry["previews"] = r.get("previews", [])
            entry["output_names"] = r.get("output_names", [])
            entry["output_files"] = r.get("output_files", [])
            entry["stdout"] = r.get("stdout", "")
        history.append(entry)
    return jsonify({
        "history": history,
        "name": s.get("name", "会话"),
        "files": [f["file_name"] for f in s.get("files_info", [])],
        "schema": s.get("schema_prompt", ""),
    })


@app.route("/api/download/<session_id>", methods=["GET"])
def download_result(session_id: str):
    """下载最新的结果文件"""
    files = _find_latest_outputs(str(OUTPUT_DIR), session_id)
    if not files:
        return jsonify({"error": "没有可下载的结果文件"}), 404

    latest = files[-1]
    return send_file(
        latest,
        as_attachment=True,
        download_name=Path(latest).name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.route("/api/download/file/<filename>", methods=["GET"])
def download_file(filename: str):
    """按文件名下载"""
    file_path = OUTPUT_DIR / filename
    if not file_path.exists():
        return jsonify({"error": "文件不存在"}), 404
    return send_file(
        str(file_path),
        as_attachment=True,
        download_name=filename
    )


@app.route("/api/chart/<filename>", methods=["GET"])
def serve_chart(filename: str):
    """内联展示图表图片（用于 <img src>）"""
    file_path = OUTPUT_DIR / filename
    if not file_path.exists():
        return "", 404
    ext = filename.lower()
    if ext.endswith(".png"):
        mimetype = "image/png"
    elif ext.endswith(".jpg") or ext.endswith(".jpeg"):
        mimetype = "image/jpeg"
    else:
        mimetype = "image/png"
    return send_file(str(file_path), mimetype=mimetype)


# ─────────────────────────────────────────
# 记忆 API
# ─────────────────────────────────────────

@app.route("/api/memory", methods=["GET"])
def get_memory_list():
    """查看所有记忆"""
    entries = mem_module.list_memories()
    return jsonify({
        "memories": [e.to_dict() for e in entries],
        "count": len(entries),
    })


@app.route("/api/memory", methods=["POST"])
def add_memory_entry():
    """保存记忆（显式添加）"""
    data = request.get_json() or {}
    pattern = data.get("pattern", "").strip()
    content = data.get("content", "").strip()
    if not content:
        return jsonify({"error": "记忆内容不能为空"}), 400
    if not pattern:
        # 自动生成 pattern
        pattern = mem_module._auto_pattern(content)
    entry = mem_module.add_memory(pattern=pattern, content=content)
    return jsonify({"status": "ok", "entry": entry.to_dict()})


@app.route("/api/memory/<entry_id>", methods=["DELETE"])
def delete_memory_entry(entry_id: str):
    """删除指定记忆"""
    ok = mem_module.remove_memory(entry_id)
    if ok:
        return jsonify({"status": "ok", "removed": entry_id})
    return jsonify({"error": f"未找到记忆 #{entry_id}"}), 404


@app.route("/api/memory/search", methods=["GET"])
def search_memory():
    """搜索记忆"""
    keyword = request.args.get("q", "").strip()
    if not keyword:
        return jsonify({"error": "关键词不能为空"}), 400
    entries = mem_module.search_memories(keyword)
    return jsonify({
        "results": [e.to_dict() for e in entries],
        "count": len(entries),
    })


@app.route("/api/memory/match", methods=["POST"])
def match_memory():
    """测试：查看某段文本会匹配哪些记忆"""
    data = request.get_json() or {}
    text = data.get("text", "")
    matched = mem_module.match_memories(text)
    return jsonify({
        "matched": [e.to_dict() for e in matched],
        "count": len(matched),
    })


@app.route("/api/file/<session_id>/<file_name>", methods=["DELETE"])
def delete_file(session_id: str, file_name: str):
    """删除指定的数据源文件"""
    from urllib.parse import unquote
    file_name = unquote(file_name)

    s = sessions.get(session_id)
    if not s:
        return jsonify({"error": "会话不存在"}), 404

    # 查找并移除文件信息
    target_info = None
    for fi in s["files_info"]:
        if fi["file_name"] == file_name:
            target_info = fi
            break

    if not target_info:
        return jsonify({"error": f"文件 '{file_name}' 不存在"}), 404

    # 删除物理文件
    file_path = Path(target_info["file_path"])
    if file_path.exists():
        try:
            file_path.unlink()
        except Exception:
            pass  # 忽略删除失败

    # 从 files_info 移除
    s["files_info"].remove(target_info)

    # 从 input_dfs 移除对应的 DataFrame
    # 根据 sheet 名构建变量名规则来匹配
    to_remove_keys = []
    for key in list(s["input_dfs"].keys()):
        # 变量名中包含文件名（不含扩展名）的认为是该文件的 DataFrame
        stem = Path(file_name).stem.replace(' ', '_').replace('-', '_')
        if stem in key or key.startswith(f"df_{stem}"):
            to_remove_keys.append(key)
    for key in to_remove_keys:
        del s["input_dfs"][key]

    # 重建 schema prompt（仅当 files_info 含完整 sheets 时；否则留空，等下次上传/切换时重建）
    if s["files_info"]:
        if s["files_info"] and "sheets" in s["files_info"][0]:
            s["schema_prompt"] = build_schema_prompt(s["files_info"])
        else:
            s["schema_prompt"] = ""
    else:
        s["schema_prompt"] = ""

    # 持久化变更到磁盘（files_info 已更新，物理文件已删除）
    _save_session_meta(session_id)

    # 重置 LLM 对话上下文（因为数据源变了，之前的分析代码可能引用了已删的变量）
    s["generator"].reset_conversation()
    # 不清空 history，保留对话记录；用户可继续对话，只是分析时无法再引用已删数据源

    return jsonify({
        "status": "ok",
        "removed": file_name,
        "remaining_files": [f["file_name"] for f in s["files_info"]],
        "dataframe_vars": list(s["input_dfs"].keys()),
    })


@app.route("/api/schema/<session_id>", methods=["GET"])
def get_schema(session_id: str):
    """获取当前会话的数据结构描述"""
    s = sessions.get(session_id)
    if not s:
        return jsonify({"error": "会话不存在"}), 404
    return jsonify({
        "schema": s["schema_prompt"],
        "dataframe_vars": list(s["input_dfs"].keys()),
        "files": [f["file_name"] for f in s["files_info"]],
    })


# ─────────────────────────────────────────
# 工具函数
# ─────────────────────────────────────────

def _find_latest_outputs(output_dir: str, session_id: str) -> List[str]:
    """查找指定会话的最新输出文件"""
    output_path = Path(output_dir)
    files = sorted(
        output_path.glob(f"result_{session_id}_*.xlsx"),
        key=lambda p: p.stat().st_mtime
    )
    return [str(f) for f in files]


# ─────────────────────────────────────────
# 启动
# ─────────────────────────────────────────

if __name__ == "__main__":
    port = int(os.getenv("FLASK_PORT", "5000"))
    print(f"\nExcel Agent started: http://localhost:{port}")
    print(f"Upload dir: {UPLOAD_DIR}")
    print(f"Output dir: {OUTPUT_DIR}\n")
    app.run(host="0.0.0.0", port=port, debug=False)
