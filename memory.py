"""
记忆模块 - 简约正则匹配记忆系统

设计原则：
- 每条记忆由用户通过"记住:"命令显式保存
- 加载时通过正则自动匹配相关性
- 每条记忆含: id / pattern(正则) / content / created_at

记忆命令：
  记住:内容            → 存入记忆（自动从内容中抽取关键词作 pattern）
  记住:pattern|内容    → 存入记忆（手动指定正则 pattern）
  查看记忆             → 列出所有记忆
  删除记忆:id           → 删除指定记忆
  搜索记忆:关键词        → 模糊搜索记忆内容
"""

import os
import re
import uuid
import json
import fnmatch
from pathlib import Path
from datetime import datetime
from typing import List, Optional

BASE_DIR = Path(__file__).parent
MEMORY_FILE = BASE_DIR / "memory.json"


# ─────────────────────────────────────────
# 数据结构
# ─────────────────────────────────────────

class MemoryEntry:
    def __init__(self, pattern: str, content: str, entry_id: str = None, created_at: str = None):
        self.id = entry_id or str(uuid.uuid4())[:8]
        self.pattern = pattern        # 正则表达式字符串
        self.content = content         # 记忆内容
        self.created_at = created_at or datetime.now().isoformat()

    def to_dict(self) -> dict:
        return {
            "id": self.id,
            "pattern": self.pattern,
            "content": self.content,
            "created_at": self.created_at,
        }

    @classmethod
    def from_dict(cls, d: dict) -> "MemoryEntry":
        return cls(
            entry_id=d.get("id", ""),
            pattern=d.get("pattern", ""),
            content=d.get("content", ""),
            created_at=d.get("created_at", ""),
        )

    def matches(self, text: str) -> bool:
        """检查记忆的 pattern 是否匹配给定文本"""
        try:
            return bool(re.search(self.pattern, text, re.IGNORECASE))
        except re.error:
            # 无效正则，退化为字面匹配
            return self.pattern.lower() in text.lower()


# ─────────────────────────────────────────
# 存储层
# ─────────────────────────────────────────

def _load_all() -> List[MemoryEntry]:
    if not MEMORY_FILE.exists():
        return []
    try:
        data = json.loads(MEMORY_FILE.read_text(encoding="utf-8"))
        return [MemoryEntry.from_dict(e) for e in data.get("entries", [])]
    except (json.JSONDecodeError, KeyError):
        return []


def _save_all(entries: List[MemoryEntry]):
    data = {"entries": [e.to_dict() for e in entries]}
    MEMORY_FILE.write_text(
        json.dumps(data, ensure_ascii=False, indent=2),
        encoding="utf-8"
    )


# ─────────────────────────────────────────
# 核心 API
# ─────────────────────────────────────────

def add_memory(pattern: str, content: str) -> MemoryEntry:
    """
    添加一条记忆
    pattern: 正则表达式字符串
    content: 记忆内容
    """
    entry = MemoryEntry(pattern=pattern, content=content)
    entries = _load_all()
    entries.append(entry)
    _save_all(entries)
    return entry


def remove_memory(entry_id: str) -> bool:
    """删除指定 id 的记忆，返回是否成功"""
    entries = _load_all()
    before = len(entries)
    entries = [e for e in entries if e.id != entry_id]
    if len(entries) < before:
        _save_all(entries)
        return True
    return False


def list_memories() -> List[MemoryEntry]:
    """列出所有记忆"""
    return _load_all()


def search_memories(keyword: str) -> List[MemoryEntry]:
    """模糊搜索记忆内容"""
    entries = _load_all()
    kw = keyword.lower()
    return [
        e for e in entries
        if kw in e.content.lower() or kw in e.pattern.lower()
    ]


def match_memories(text: str) -> List[MemoryEntry]:
    """
    自动匹配：返回所有 pattern 能匹配给定文本的记忆
    """
    entries = _load_all()
    matched = []
    for e in entries:
        try:
            if re.search(e.pattern, text, re.IGNORECASE):
                matched.append(e)
        except re.error:
            # 无效正则，降级为模糊匹配
            if fnmatch.fnmatch(text.lower(), f"*{e.pattern.lower()}*"):
                matched.append(e)
    return matched


# ─────────────────────────────────────────
# 命令解析
# ─────────────────────────────────────────

class MemoryCommand:
    """记忆命令解析结果"""
    SAVE = "save"
    LIST = "list"
    DELETE = "delete"
    SEARCH = "search"
    NONE = "none"


def parse_command(text: str) -> tuple:
    """
    解析用户输入是否包含记忆命令
    返回: (command_type, args)
      command_type = MemoryCommand.NONE 表示不是命令，正常透传
    """
    text = text.strip()

    # 记住: [pattern|] 内容
    if text.startswith("记住:"):
        body = text[3:].strip()  # 去掉 "记住:"
        # 格式: pattern|内容  或  直接是内容
        if "|" in body:
            parts = body.split("|", 1)
            pattern = parts[0].strip()
            content = parts[1].strip()
        else:
            # 自动从内容中抽取关键词生成 pattern
            content = body
            pattern = _auto_pattern(content)
        return MemoryCommand.SAVE, (pattern, content)

    # 查看记忆
    if text == "查看记忆":
        return MemoryCommand.LIST, ()

    # 删除记忆:id
    if text.startswith("删除记忆:"):
        entry_id = text[4:].strip()   # 去掉 "删除记忆:"
        return MemoryCommand.DELETE, (entry_id,)

    # 搜索记忆:关键词
    if text.startswith("搜索记忆:"):
        keyword = text[5:].strip()   # 去掉 "搜索记忆:"
        return MemoryCommand.SEARCH, (keyword,)

    return MemoryCommand.NONE, ()


def _auto_pattern(content: str, max_kw: int = 4) -> str:
    """
    从内容中自动抽取关键词，生成简洁的正则 pattern
    - 取数字、字母、汉字组合的词
    - 取长度 >= 2 的词
    - 最多取 max_kw 个
    """
    # 提取中文词（连续汉字）和英文词（连续字母）
    chinese_words = re.findall(r'[\u4e00-\u9fff]{2,}', content)
    english_words = re.findall(r'[a-zA-Z0-9]{2,}', content)
    words = chinese_words + english_words
    # 去重并按长度降序
    unique_words = list(dict.fromkeys(w for w in words if len(w) >= 2))
    unique_words.sort(key=len, reverse=True)
    selected = unique_words[:max_kw]
    if not selected:
        return re.escape(content[:20])
    # 用 "|" 连接多个关键词，任一匹配即触发
    return "|".join(re.escape(w) for w in selected)


# ─────────────────────────────────────────
# 注入上下文
# ─────────────────────────────────────────

def build_memory_context(text: str) -> str:
    """
    给定用户请求文本，自动匹配相关记忆，构建记忆上下文片段
    如果没有匹配的记忆，返回空字符串
    """
    matched = match_memories(text)
    if not matched:
        return ""

    blocks = ["\n\n## 相关记忆\n"]
    for e in matched:
        blocks.append(f"【记忆 #{e.id}】{e.content}")
    blocks.append("（以上记忆来自你的历史偏好，可供借鉴参考）\n")
    return "\n".join(blocks)


def format_memory_list(entries: List[MemoryEntry]) -> str:
    """格式化记忆列表，用于展示"""
    if not entries:
        return "暂无记忆，快用「记住:xxx」来保存你的第一条记忆吧！"

    lines = [f"共 {len(entries)} 条记忆：\n"]
    for e in entries:
        preview = e.content[:40] + ("..." if len(e.content) > 40 else "")
        lines.append(f"  [{e.id}] pattern={e.pattern!r}  |  {preview}")
    lines.append("\n提示：删除用「删除记忆:id」")
    return "\n".join(lines)
