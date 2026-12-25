"""Deterministic routing to bundled masters and native components."""
from __future__ import annotations
import json
from dataclasses import dataclass
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DEFAULT_MASTERS = {"L1": "assets/母版/L1占位母版.pptx", "L2": "assets/母版/L2占位母版.pptx", "L3": "assets/母版/L3占位母版.pptx", "summary": "assets/母版/共用替换页-一页总结示例版.pptx"}
MASTER_REGISTRY = ROOT / "master_registry.json"

@dataclass(frozen=True)
class Prototype:
    master_id: str
    page: int
    slots: dict[str, str]
    def bind(self, values: dict) -> dict:
        return {slot: values[key] for slot, key in self.slots.items() if key in values}

def masters() -> dict:
    entries = json.loads(MASTER_REGISTRY.read_text(encoding="utf-8"))["masters"] if MASTER_REGISTRY.exists() else DEFAULT_MASTERS
    return {key: (ROOT / value).resolve() for key, value in entries.items()}

def components() -> dict:
    path = ROOT / "assets" / "小古文模板库" / "组件索引.json"
    return {x["key"]: x for x in json.loads(path.read_text(encoding="utf-8-sig"))["components"]}

def capacity_profile(kind: str, *, chars: int = 0, lines: int = 0, terms: int = 0) -> str:
    if kind in {"fulltext", "reading", "appreciation_full"}:
        size = chars if chars else lines * 20
        return "S" if size <= 60 else "M" if size <= 110 else "L"
    if kind == "study_split":
        if not (1 <= terms <= 5): raise ValueError("分栏释词单板词条数必须为 1–5（超过 4–5 条请翻板清空重排）")
        return str(min(3, terms))
    if kind == "summary": return "1col" if terms <= 5 else "2col" if terms <= 12 else "3col"
    raise ValueError(f"未知 capacity_profile 类型：{kind}")

def select_prototype(kind: str, level: str, priority: str = "P3", *, page: int | None = None) -> Prototype:
    if level not in {"L1", "L2", "L3"} or priority not in {f"P{i}" for i in range(7)}: raise ValueError("level 必须为 L1/L2/L3，priority 必须为 P0–P6")
    pages = {"cover": 1, "section": 3, "reading": 4, "fulltext": 2, "study_wide": 11, "study_split": 1, "prompt": 1, "appreciation": 30, "summary": 16, "board": 1}
    if kind not in pages: raise ValueError(f"未知原型类型：{kind}")
    master = "summary" if kind == "summary" else level if kind in {"cover", "section", "reading", "fulltext"} else "shared"
    return Prototype(master, page or pages[kind], {"title": "title", "body": "text", "definitions": "definitions"})
