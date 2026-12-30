"""Compile closed-set semantic actions into render_lesson-compatible plans."""
from __future__ import annotations
import argparse, json, re
from pathlib import Path
from prototype_registry import capacity_profile, select_prototype
from lesson_policy import POLICY, body_text, compact, content_errors, default_lesson_citation, definition_headword
from study_group import normalize_chinese_punctuation, normalize_slide_visible_text

def load_actions(path: Path) -> dict:
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(data.get("actions"), list): raise ValueError("actions.json 必须包含 actions 数组")
    return data

def parse_structure_chain(text: str) -> list[str]:
    found = re.search(r"【清板书：([^】]+)】", text)
    return [v.strip() for v in re.split(r"→|->", found.group(1)) if v.strip()] if found else []

def _format_def(definition):
    if isinstance(definition, dict) and 'text' not in definition and 'word' in definition and 'meaning' in definition:
        return {**definition, 'text': f'{definition["word"]}：{definition["meaning"]}'}
    return definition

def _expand_study_steps(base: dict, steps: list[dict], base_id: str) -> list[dict]:
    """Expand study steps with optional deterministic same-board accumulation & overflow flip.
    When `accumulate` is True (or omitted when every step provides <=1 definition and does not manual-stack),
    definitions and red markers accumulate in lockstep up to `board_capacity` (default 4..5) and reset cleanly on overflow
    or `reset_board: true`.
    """
    cap = int(base.get('board_capacity') or POLICY.get('definition_policy', {}).get('board_capacity_max', 5))
    cap = max(1, min(5, cap))
    explicit_stack = any(len(s.get('definitions') or []) > 1 for s in steps if isinstance(s, dict))
    auto_acc = bool(base.get('accumulate', not explicit_stack))
    acc_defs: list = []
    acc_reds: list = []
    acc_red_refs: list = []
    board_idx = 1
    prev_was_study = False
    out = []
    for index, step in enumerate(steps, 1):
        if not isinstance(step, dict):
            raise ValueError(f'action「{base_id}」的第 {index} 个 step 必须为对象')
        item = {k: v for k, v in {**base, **step}.items() if k not in {'accumulate', 'board_capacity', 'reset_board'}}
        item.setdefault("id", f"{base_id}-{index}")
        if item.get('type') == 'study' and not step.get('syntax'):
            step_defs = list(step.get('definitions') or [])
            if index > 1 and not prev_was_study:
                board_idx += 1
            if auto_acc:
                step_reds = list(step.get('red') or [])
                step_refs = list(step.get('red_refs') or [])
                if step.get('reset_board') or (acc_defs and len(acc_defs) + len(step_defs) > cap):
                    acc_defs, acc_reds, acc_red_refs = [], [], []
                    if index > 1 and prev_was_study:
                        board_idx += 1
                for d in step_defs:
                    hw = definition_headword(d)
                    if not any(definition_headword(x) == hw for x in acc_defs):
                        acc_defs.append(d)
                for r in step_reds:
                    if r not in acc_reds:
                        acc_reds.append(r)
                if not step_reds and step_defs:
                    # Auto-derive red from headword when step omitted explicit red
                    txt = body_text(item)
                    for d in step_defs:
                        hw = definition_headword(d)
                        if hw and txt and txt.count(hw) == 1 and hw not in acc_reds:
                            acc_reds.append(hw)
                for rf in step_refs:
                    if rf not in acc_red_refs:
                        acc_red_refs.append(rf)
                item['definitions'] = list(acc_defs)
                if acc_reds:
                    item['red'] = list(acc_reds)
                if acc_red_refs:
                    item['red_refs'] = list(acc_red_refs)
            elif step.get('reset_board') and index > 1 and prev_was_study:
                board_idx += 1
            item.setdefault('board_group_id', f'{base_id}#b{board_idx}')
            prev_was_study = True
        else:
            acc_defs, acc_reds, acc_red_refs = [], [], []
            prev_was_study = False
        out.append(item)
    return out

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
            base = {key: value for key, value in action.items() if key not in {'nodes', 'node_notes', 'node_highlights', 'node_colors', 'intro_note', 'outro_note', 'notes', 'highlight', 'marks', 'focus', 'label', 'callout', 'callouts', 'red', 'red_refs', 'board', 'focus_note', 'theme_tag', 'sequence_cards', 'title_note'}}
            if action.get('intro_note'):
                _append({**base, 'type': 'reading', 'reading_intro': True, 'notes': action['intro_note']}, level, slides, trace, state)
            node_highlights = action.get("node_highlights") or {}
            node_colors = action.get("node_colors") or {}
            echo_count = 0
            for index, node in enumerate(nodes):
                note = node_notes.get(node) if isinstance(node_notes, dict) else node_notes[index]
                if not isinstance(note, str) or not note.strip():
                    raise ValueError(f'reading_chain 节点「{node}」缺少非空口播切片')
                hl = node_highlights.get(node, node)
                if isinstance(hl, str) and compact(note) == compact(hl) and fulltext and compact(hl) in compact(fulltext):
                    echo_count += 1
                item = {**base, "type": "reading", "label": node, "focus": hl, 'notes': note}
                if node in node_colors:
                    item['color'] = node_colors[node]
                _append(item, level, slides, trace, state)
            if action.get('intro_note') and echo_count == len(nodes) and len(action['intro_note']) > 25:
                raise ValueError('reading_chain.node_notes 不得机械回填古文原句、把整段口播全堆在 intro_note；请将总述口播按讲到哪一处切分到 intro_note 与各节点 node_notes')
            if action.get('outro_note'):
                _append({**base, 'type': 'reading', 'reading_intro': True, 'notes': action['outro_note']}, level, slides, trace, state)
        elif isinstance(action.get("steps"), list):
            steps = action["steps"]
            if not steps:
                raise ValueError(f'action「{action.get("id", action.get("type", ""))}」的 steps 不能为空')
            per_step_keys = {
                'id', 'steps', 'notes', 'highlight', 'marks', 'focus', 'label',
                'callout', 'callouts', 'red', 'red_refs', 'definitions',
                'definition_ids', 'board', 'focus_note', 'theme_tag',
                'sequence_cards', 'title_note', 'board_task', 'translation', 'inline_notes',
                'reading_intro', 'merge_reason', 'highlight_citation', 'color',
                'reset_board', 'highlight_row', 'highlight_rows', 'highlight_col', 'rows',
                'accumulate_marks', 'reset_marks', 'clear_marks',
            }
            base = {key: value for key, value in action.items() if key not in per_step_keys}
            base_id = action.get("id", action.get("type", "step"))
            action_type = action.get('type')
            expanded = _expand_study_steps(base, steps, base_id) if action_type == 'study' else None
            if expanded is None:
                expanded = []
                acc_marks_enabled = (action_type == 'appreciation' and bool(action.get('accumulate_marks')))
                acc_marks: list = []
                last_theme_key = None
                active_theme_tag = None
                app_board_count = sum(1 for st in steps if isinstance(st, dict) and st.get('board')) if action_type == 'appreciation' else 0
                for index, step in enumerate(steps, 1):
                    if not isinstance(step, dict):
                        raise ValueError(f'action「{base_id}」的第 {index} 个 step 必须为对象')
                    item = {k: v for k, v in {**base, **step}.items() if k not in {'accumulate_marks', 'reset_marks', 'clear_marks'}}
                    item.setdefault("id", f"{base_id}-{index}")
                    if action_type in ('board', 'table'):
                        item.setdefault('board_group_id', f'{base_id}#g1')
                    elif action_type == 'appreciation':
                        if app_board_count >= 2 and item.get('board'):
                            item.setdefault('board_group_id', f'{base_id}#ab1')
                        if acc_marks_enabled:
                            cur_theme_key = (
                                json.dumps(item.get('theme_tag'), ensure_ascii=False, sort_keys=True)
                                if item.get('theme_tag') is not None else last_theme_key
                            )
                            if (
                                step.get('reset_marks')
                                or step.get('clear_marks')
                                or (item.get('theme_tag') is not None and last_theme_key is not None and cur_theme_key != last_theme_key)
                            ):
                                acc_marks = []
                            if step.get('theme_tag') is not None:
                                if step['theme_tag'] == '':
                                    active_theme_tag = None
                                    last_theme_key = None
                                    item.pop('theme_tag', None)
                                else:
                                    active_theme_tag = item['theme_tag']
                                    last_theme_key = cur_theme_key
                            if step.get('clear_marks'):
                                acc_marks = []
                                item.pop('marks', None)
                                item.pop('highlight', None)
                                if 'theme_tag' not in step:
                                    active_theme_tag = None
                                    last_theme_key = None
                                    item.pop('theme_tag', None)
                            else:
                                if 'theme_tag' not in step and active_theme_tag is not None:
                                    item['theme_tag'] = active_theme_tag
                                step_marks = list(step.get('marks') or ([step['highlight']] if step.get('highlight') else []))
                                for mk in step_marks:
                                    if mk not in acc_marks:
                                        acc_marks.append(mk)
                                if acc_marks:
                                    item['marks'] = list(acc_marks)
                                    item.pop('highlight', None)
                    expanded.append(item)
            for item in expanded:
                if item.get('type') == 'appreciation' and fulltext and compact(body_text(item)) == compact(fulltext) and not item.get('require_green_frame'):
                    item = {**item, 'reuse_fulltext': True}
                _append(item, level, slides, trace, state)
        else:
            if action.get('type') == 'appreciation' and fulltext and compact(body_text(action)) == compact(fulltext) and not action.get('require_green_frame'):
                action = {**action, 'reuse_fulltext': True}
            _append(action, level, slides, trace, state)
    valid_presets = tuple(POLICY['layout_policy']['style_presets'].keys())
    style_preset = actions.get("style_preset")
    if style_preset is not None and style_preset not in valid_presets:
        raise ValueError(f"不支持的体裁预设 style_preset：{style_preset}（可选：{' / '.join(valid_presets)}）")
    plan = {
        "level": level,
        "title": title,
        "author": actions.get("author", ""),
        "book_citation": actions.get("book_citation", ""),
        "lesson_citation": actions.get("lesson_citation") or default_lesson_citation(title),
        "third_section_title": actions.get("third_section_title", "品读"),
        "slides": slides,
    }
    if style_preset:
        plan["style_preset"] = style_preset
    if isinstance(actions.get("pedagogy_plan"), dict):
        plan["pedagogy_plan"] = actions["pedagogy_plan"]
    for _tk in ("title", "author", "book_citation", "lesson_citation", "third_section_title"):
        if isinstance(plan.get(_tk), str):
            plan[_tk] = normalize_chinese_punctuation(plan[_tk])
    plan["slides"] = [normalize_slide_visible_text(sl) for sl in plan["slides"]]
    errors = content_errors(plan, source)
    if errors:
        raise ValueError('\n'.join(errors))
    return plan, {"schema_version": 1, "pages": trace}

def _infer_study_highlight(original: str, item: dict) -> str | None:
    """Derive a clean clause/sentence highlight containing the latest target word when study_split omitted highlight."""
    text = str(original or '').strip()
    if not text:
        return None
    # Prefer the latest newly introduced word (last red item or last definition headword)
    candidates: list[str] = []
    reds = item.get('red') or []
    if reds:
        last_r = reds[-1]
        rtxt = last_r.get('text', '') if isinstance(last_r, dict) else str(last_r)
        if rtxt.strip():
            candidates.append(rtxt.strip())
    defs = item.get('definitions') or []
    if defs:
        hw = definition_headword(defs[-1])
        if hw:
            candidates.append(hw)
    target = next((c for c in candidates if c and c in text), None)
    if not target:
        return None
    # Locate occurrence (respect explicit occurrence on dict red if given)
    occ = 1
    if reds and isinstance(reds[-1], dict) and reds[-1].get('occurrence'):
        try:
            occ = max(1, int(reds[-1]['occurrence']))
        except Exception:
            occ = 1
    pos = -1
    start_search = 0
    for _ in range(occ):
        pos = text.find(target, start_search)
        if pos < 0:
            break
        start_search = pos + 1
    if pos < 0:
        return None
    # First split by major sentence boundaries (。！？；\n)
    major_parts = [m.span() for m in re.finditer(r'[^。！？；\r\n]+[。！？；]?', text)]
    sent_span = next(((a, b) for a, b in major_parts if a <= pos < b), (0, len(text)))
    sent = text[sent_span[0]:sent_span[1]].strip()
    if sent and len(sent) <= 30 and text.count(sent) == 1:
        return sent
    # If the major sentence is long (>30 chars), narrow to clause(s) around the target word
    sub_parts = [m.span() for m in re.finditer(r'[^，。！？；：、\r\n]+[，。！？；：、]?', text[sent_span[0]:sent_span[1]])]
    rel_pos = pos - sent_span[0]
    sub_idx = next((i for i, (a, b) in enumerate(sub_parts) if a <= rel_pos < b), None)
    if sub_idx is not None:
        a, b = sub_parts[sub_idx]
        clause = text[sent_span[0] + a : sent_span[0] + b].strip()
        # Avoid tiny 2-4 char orphan stubs by pairing with an adjacent clause when short
        if len(clause) <= 5 and sub_idx + 1 < len(sub_parts):
            clause = text[sent_span[0] + a : sent_span[0] + sub_parts[sub_idx + 1][1]].strip()
        elif len(clause) <= 5 and sub_idx > 0:
            clause = text[sent_span[0] + sub_parts[sub_idx - 1][0] : sent_span[0] + b].strip()
        if clause and text.count(clause) == 1:
            return clause
    if sent and text.count(sent) == 1:
        return sent
    return None


def _append(action, level, slides, trace, state):
    mapping = {"opening":"cover", "fulltext":"fulltext", "reading":"reading", "section":"section", "study":"study_split", "narration":"study_wide", "prompt":"prompt", "appreciation":"appreciation", "board":"board", "table":"table", "summary":"summary", "emphasis":"board"}
    kind = action["type"]
    if kind not in mapping: raise ValueError(f"不支持的语义动作：{kind}")
    defs = action.get("definitions", [])
    if kind == "study": capacity_profile("study_split", terms=max(1, len(defs)))
    state["visible_definition_ids"] = action.get("definition_ids", [d.get("id", d.get("word", "")) if isinstance(d, dict) else definition_headword(d) for d in defs]) if defs else []
    state["active_red_refs"] = action.get("red_refs") or [r.get("text", "") if isinstance(r, dict) else str(r) for r in action.get("red", [])]
    proto_kind = "board" if mapping[kind] == "table" else mapping[kind]
    proto = select_prototype(proto_kind, level, action.get("priority", "P3"))
    spec = {k:v for k,v in action.items() if k not in {"priority", "definition_ids", "accumulate", "board_capacity", "reset_board", "board_task", "accumulate_marks", "reset_marks", "clear_marks"}}
    spec["type"] = mapping[kind]; spec.setdefault("title", action.get("section_title", "")); spec.setdefault("master_id", proto.master_id)
    if kind == 'appreciation' and not spec.get('color'):
        spec['color'] = POLICY.get('highlight_policy', {}).get('appreciation_default_color', 'blue')
    if kind in ('fulltext', 'reading', 'appreciation') and action.get('text') and not spec.get('paragraphs'):
        spec['paragraphs'] = [action['text']]
    if kind in ('study', 'narration') and action.get('text'):
        spec.setdefault('original', action['text'])
    if kind == 'study':
        spec['definitions'] = [_format_def(definition) for definition in defs]
        if spec['definitions'] and not spec.get('syntax') and not spec.get('highlight') and not spec.get('marks'):
            inferred_hl = _infer_study_highlight(spec.get('original', ''), spec)
            if inferred_hl:
                spec['highlight'] = inferred_hl
            else:
                raise ValueError(
                    f"study 动作「{action.get('id', f'a{len(slides)+1:02d}')}」缺少左侧原文高亮刷条（highlight/marks），"
                    f"且无法唯一自动定位当前讲词所在分句，请显式填写 highlight"
                )
    if kind == "emphasis": spec["emphasis_kind"] = "EXPLICIT_TERM_EMPHASIS"
    slides.append(spec)
    trace.append({"page":len(slides), "action_ids":action.get("action_ids", [action.get("id", f"a{len(slides):02d}")]), "visible_definition_ids":list(state["visible_definition_ids"]), "active_red_refs":list(state["active_red_refs"]), "rule_ids":action.get("rule_ids", []), "master_id":proto.master_id})

def main(argv=None):
    p=argparse.ArgumentParser(description=__doc__); p.add_argument("source",type=Path); p.add_argument("actions",type=Path); p.add_argument("--plan",type=Path,required=True); p.add_argument("--trace",type=Path,required=True); a=p.parse_args(argv)
    try:
        from auto_update import maybe_sync_in_background
        maybe_sync_in_background()
    except Exception:
        pass
    plan,trace=compile_plan(a.source.read_text(encoding="utf-8-sig"),load_actions(a.actions))
    a.plan.write_text(json.dumps(plan,ensure_ascii=False,indent=2),encoding="utf-8"); a.trace.write_text(json.dumps(trace,ensure_ascii=False,indent=2),encoding="utf-8"); print(f"compiled {len(plan['slides'])} pages")
if __name__ == "__main__": main()
