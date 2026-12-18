"""Compile closed-set semantic actions into render_lesson-compatible plans."""
from __future__ import annotations
import argparse, json, re
from pathlib import Path
from prototype_registry import capacity_profile, select_prototype
from lesson_policy import body_text, compact, content_errors

def load_actions(path: Path) -> dict:
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(data.get("actions"), list): raise ValueError("actions.json 必须包含 actions 数组")
    return data

def parse_structure_chain(text: str) -> list[str]:
    found = re.search(r"【清板书：([^】]+)】", text)
    return [v.strip() for v in re.split(r"→|->", found.group(1)) if v.strip()] if found else []

def compile_plan(source: str, actions: dict) -> tuple[dict, dict]:
    level, title = actions.get("level", "L1"), actions.get("title", "未命名")
    slides, trace, state = [], [], {"visible_definition_ids": [], "active_red_refs": []}
    fulltext = next((body_text(action) for action in actions['actions'] if action.get('type') == 'fulltext'), '')
    for action in actions["actions"]:
        if action.get("type") == "reading_chain":
            nodes = action.get("nodes") or parse_structure_chain(source)
            node_notes = action.get('node_notes')
            if not nodes or not isinstance(node_notes, (dict, list)):
                raise ValueError('reading_chain 必须有 nodes 与逐节点 node_notes，不得把口播全堆在第一页')
            if isinstance(node_notes, list) and len(node_notes) != len(nodes):
                raise ValueError('reading_chain.node_notes 列表必须与 nodes 等长')
            base = {key: value for key, value in action.items() if key not in {'nodes', 'node_notes', 'node_highlights', 'intro_note', 'outro_note', 'notes', 'highlight', 'marks', 'focus', 'label', 'callout', 'callouts', 'red', 'red_refs', 'board', 'focus_note', 'theme_tag', 'sequence_cards', 'title_note'}}
            if action.get('intro_note'):
                _append({**base, 'type': 'reading', 'reading_intro': True, 'notes': action['intro_note']}, level, slides, trace, state)
            node_highlights = action.get("node_highlights") or {}
            echo_count = 0
            for index, node in enumerate(nodes):
                note = node_notes.get(node) if isinstance(node_notes, dict) else node_notes[index]
                if not isinstance(note, str) or not note.strip():
                    raise ValueError(f'reading_chain 节点「{node}」缺少非空口播切片')
                hl = node_highlights.get(node, node)
                if isinstance(hl, str) and compact(note) == compact(hl) and fulltext and compact(hl) in compact(fulltext):
                    echo_count += 1
                item = {**base, "type": "reading", "label": node, "focus": hl, 'notes': note}
                _append(item, level, slides, trace, state)
            if action.get('intro_note') and echo_count == len(nodes) and len(action['intro_note']) > 25:
                raise ValueError('reading_chain.node_notes 不得机械回填古文原句、把整段口播全堆在 intro_note；请将总述口播按讲到哪一处切分到 intro_note 与各节点 node_notes')
            if action.get('outro_note'):
                _append({**base, 'type': 'reading', 'reading_intro': True, 'notes': action['outro_note']}, level, slides, trace, state)
        else:
            if action.get('type') == 'appreciation' and fulltext and compact(body_text(action)) == compact(fulltext) and not action.get('require_green_frame'):
                action = {**action, 'reuse_fulltext': True}
            _append(action, level, slides, trace, state)
    plan = {"level": level, "title": title, "author": actions.get("author", ""), "book_citation": actions.get("book_citation", ""), "lesson_citation": actions.get("lesson_citation", f"——选自《{title}》"), "third_section_title": actions.get("third_section_title", "品读"), "slides": slides}
    errors = content_errors(plan, source)
    if errors:
        raise ValueError('\n'.join(errors))
    return plan, {"schema_version": 1, "pages": trace}

def _append(action, level, slides, trace, state):
    mapping = {"opening":"cover", "fulltext":"fulltext", "reading":"reading", "section":"section", "study":"study_split", "narration":"study_wide", "prompt":"prompt", "appreciation":"appreciation", "board":"board", "summary":"summary", "emphasis":"board"}
    kind = action["type"]
    if kind not in mapping: raise ValueError(f"不支持的语义动作：{kind}")
    defs = action.get("definitions", [])
    if kind == "study": capacity_profile("study_split", terms=max(1, len(defs)))
    state["visible_definition_ids"] = action.get("definition_ids", [d.get("id", d.get("word", "")) for d in defs]) if defs else []
    state["active_red_refs"] = action.get("red_refs", [])
    proto = select_prototype(mapping[kind], level, action.get("priority", "P3"))
    spec = {k:v for k,v in action.items() if k not in {"priority", "definition_ids"}}
    spec["type"] = mapping[kind]; spec.setdefault("title", action.get("section_title", "")); spec.setdefault("master_id", proto.master_id)
    if kind in ('fulltext', 'reading', 'appreciation') and action.get('text') and not spec.get('paragraphs'):
        spec['paragraphs'] = [action['text']]
    if kind in ('study', 'narration') and action.get('text'):
        spec.setdefault('original', action['text'])
    if kind == 'study':
        spec['definitions'] = [{**definition, 'text': f'{definition["word"]}：{definition["meaning"]}'}
                               if isinstance(definition, dict) and 'text' not in definition and 'word' in definition and 'meaning' in definition else definition
                               for definition in defs]
    if kind == "emphasis": spec["emphasis_kind"] = "EXPLICIT_TERM_EMPHASIS"
    slides.append(spec)
    trace.append({"page":len(slides), "action_ids":action.get("action_ids", [action.get("id", f"a{len(slides):02d}")]), "visible_definition_ids":list(state["visible_definition_ids"]), "active_red_refs":list(state["active_red_refs"]), "rule_ids":action.get("rule_ids", []), "master_id":proto.master_id})

def main(argv=None):
    p=argparse.ArgumentParser(description=__doc__); p.add_argument("source",type=Path); p.add_argument("actions",type=Path); p.add_argument("--plan",type=Path,required=True); p.add_argument("--trace",type=Path,required=True); a=p.parse_args(argv)
    plan,trace=compile_plan(a.source.read_text(encoding="utf-8-sig"),load_actions(a.actions))
    a.plan.write_text(json.dumps(plan,ensure_ascii=False,indent=2),encoding="utf-8"); a.trace.write_text(json.dumps(trace,ensure_ascii=False,indent=2),encoding="utf-8"); print(f"compiled {len(plan['slides'])} pages")
if __name__ == "__main__": main()
