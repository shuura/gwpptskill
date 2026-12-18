"""Deterministic PowerPoint COM Real-Ink Geometry Auditor.

Replaces slow, error-prone 20-minute multimodal PNG visual inspection with <1s mathematical
assertions over PowerPoint's live rendered TextFrame2.TextRange / Lines() glyph bounding boxes.

Can be called:
  1. In-process right before deck.Save() inside render_lesson.py (0s extra startup cost)
  2. Standalone via CLI: python com_geometry_audit.py deck.pptx [--report geom_report.json]
"""
from pathlib import Path
import argparse
import json
import re
import sys

sys.stdout.reconfigure(encoding="utf-8")

SLIDE_W = 960.0
SLIDE_H = 540.0
DIRTY_TOKENS = ("单击此处添加", "Click to add", "文字文字文字", "篇名占位", "词组占位", "对应释义占位")


def _shape_text(sh) -> str:
    try:
        if sh.HasTextFrame and sh.TextFrame.HasText:
            return sh.TextFrame.TextRange.Text.replace("\x0b", "\n")
    except Exception:
        pass
    return ""


def _walk_shapes(container):
    for sh in container:
        yield sh
        try:
            if sh.Type == 6:  # msoGroup
                for sub in _walk_shapes(sh.GroupItems):
                    yield sub
        except Exception:
            pass


def _rect(sh):
    return (float(sh.Left), float(sh.Top), float(sh.Left + sh.Width), float(sh.Top + sh.Height))


def _ink_rect(sh):
    try:
        tr = sh.TextFrame2.TextRange
        w, h = float(tr.BoundWidth), float(tr.BoundHeight)
        if w <= 0.1 or h <= 0.1:
            return None
        l, t = float(tr.BoundLeft), float(tr.BoundTop)
        return (l, t, l + w, t + h)
    except Exception:
        return None


def _line_ink_rects(sh):
    """Return list of (line_idx_1based, text, (l, t, r, b)) using PowerPoint's actual line wrapping."""
    out = []
    try:
        from win32com.client.dynamic import Dispatch
        tr_legacy = Dispatch(sh.TextFrame.TextRange)
        tr_legacy._FlagAsMethod("Lines")
        cnt = tr_legacy.Lines().Count
        for idx in range(1, cnt + 1):
            ln = tr_legacy.Lines(idx, 1)
            txt = ln.Text.rstrip("\r\n")
            if not txt.strip():
                continue
            l, t, w, h = float(ln.BoundLeft), float(ln.BoundTop), float(ln.BoundWidth), float(ln.BoundHeight)
            # Tighten top/bottom by 12% leading slack so natural line-spacing doesn't false-trigger on adjacent brush/callout
            pad_y = min(3.0, h * 0.12)
            out.append((idx, txt, (l, t + pad_y, l + w, t + h - pad_y)))
    except Exception:
        ir = _ink_rect(sh)
        if ir:
            out.append((1, _shape_text(sh).strip(), ir))
    return out


def _intersect(a, b):
    ix0 = max(a[0], b[0])
    iy0 = max(a[1], b[1])
    ix1 = min(a[2], b[2])
    iy1 = min(a[3], b[3])
    if ix1 > ix0 and iy1 > iy0:
        return (ix1 - ix0, iy1 - iy0)
    return (0.0, 0.0)


def _cjk_count(s: str) -> int:
    return sum(1 for ch in s if "\u4e00" <= ch <= "\u9fff")


def severe_callout_overlap(callout, line, font_size):
    width, height = _intersect(callout, line)
    line_area = max(1.0, (line[2] - line[0]) * (line[3] - line[1]))
    large_area = width * height / line_area > 0.12
    hidden_glyph = width >= font_size * 0.75 and height >= font_size * 0.7
    return width > 2.5 and height > 0.35 * font_size and (large_area or hidden_glyph)


def audit_open_deck(deck) -> dict:
    errors = []
    warnings = []

    def err(page, code, msg):
        errors.append({"page": page, "code": code, "message": msg})

    def warn(page, code, msg):
        warnings.append({"page": page, "code": code, "message": msg})

    fulltext_baseline = None  # (plain_text, [(round_l, round_t, line_txt)], has_citation)
    appreciation_modes = []   # [(page, has_green_frame)]

    for p_idx in range(1, deck.Slides.Count + 1):
        sld = deck.Slides.Item(p_idx)
        top_shapes = list(sld.Shapes)
        all_shapes = list(_walk_shapes(top_shapes))

        body_shapes = []
        meta_text_shapes = []
        callout_shapes = []
        board_shapes = []
        has_citation = False
        has_appreciation_banner = False
        has_appreciation_green_frame = False

        for sh in all_shapes:
            nm = sh.Name or ""
            txt = _shape_text(sh).strip()

            # 1. Dirty placeholder check
            if txt == "vv" or any(tok in txt for tok in DIRTY_TOKENS):
                err(p_idx, "脏占位残留", f"对象 {nm!r} 残留模板占位文字：{txt[:24]!r}")

            if txt.startswith("——选自") or nm.endswith("｜出处") or nm == "固定出处":
                has_citation = True
            if txt.endswith("品读") and len(txt) <= 6:
                has_appreciation_banner = True
            if nm == "品读｜原文框":
                has_appreciation_green_frame = True

            # 2. Out-of-canvas check for visible text-bearing shapes & key boards
            if txt:
                ir = _ink_rect(sh)
                if ir and (ir[0] < -4.0 or ir[1] < -4.0 or ir[2] > SLIDE_W + 4.0 or ir[3] > SLIDE_H + 4.0):
                    err(p_idx, "文字出画布", f"对象 {nm!r} 文字墨迹超出 960×540 画布：{tuple(round(v,1) for v in ir)}")

            if nm in ("课文原文", "全文｜原文", "研读｜原文", "品读｜原文") and not txt.startswith("——"):
                body_shapes.append(sh)
            elif nm in ("全文｜篇名", "全文｜出处", "研读｜出处", "品读｜出处", "品读｜篇名", "全文｜作者") and txt:
                meta_text_shapes.append(sh)
            elif nm.startswith(("花字｜", "通读花字｜", "通读｜结构花字")):
                callout_shapes.append(sh)

        for sh in top_shapes:
            nm = sh.Name or ""
            if nm.startswith("板子｜"):
                board_shapes.append(sh)
                rc = _rect(sh)
                if rc[0] < -6.0 or rc[1] < -6.0 or rc[2] > SLIDE_W + 6.0 or rc[3] > SLIDE_H + 6.0:
                    err(p_idx, "组件出画布", f"组件 {nm!r} 超出 960×540 画布：{tuple(round(v,1) for v in rc)}")

        # 3. Orphan last-line check (including 2-line texts like "断之有 / 丝。") & callout collision check
        for b_sh in body_shapes:
            lines = _line_ink_rects(b_sh)
            # Check per-paragraph orphan lines (>=2 lines in same paragraph ending with <=1 CJK char)
            full_txt = _shape_text(b_sh).strip()
            if "\n" not in full_txt and "\r" not in full_txt and len(lines) >= 2:
                last_cjk = _cjk_count(lines[-1][1])
                if last_cjk <= 1:
                    err(p_idx, "孤字断行", f"{b_sh.Name!r} 共 {len(lines)} 行，末行仅剩 {last_cjk} 个汉字（{lines[-1][1]!r}），需微调字号或框宽避免孤字")

            # Callout vs body glyph ink overlap
            for c_sh in callout_shapes:
                c_ir = _ink_rect(c_sh) or _rect(c_sh)
                # Expand by 2pt for 3D bevel/stroke outline
                c_box = (c_ir[0] - 2.0, c_ir[1] - 2.0, c_ir[2] + 2.0, c_ir[3] + 2.0)
                for ln_no, ln_txt, ln_box in lines:
                    iw, ih = _intersect(c_box, ln_box)
                    if severe_callout_overlap(c_box, ln_box, float(b_sh.TextFrame2.TextRange.Font.Size)):
                        err(p_idx, "花字压正文", f"{c_sh.Name!r}（{_shape_text(c_sh).strip()!r}）压盖正文第 {ln_no} 行「{ln_txt[:14]}」({iw:.1f}×{ih:.1f}pt)")

            # Bottom board vs body glyph ink overlap
            for bd_sh in board_shapes:
                bd_box = _rect(bd_sh)
                for ln_no, ln_txt, ln_box in lines:
                    iw, ih = _intersect(bd_box, ln_box)
                    if iw > 2.0 and ih > 2.0:
                        err(p_idx, "板书压正文", f"{bd_sh.Name!r} 压盖正文第 {ln_no} 行「{ln_txt[:14]}」({iw:.1f}×{ih:.1f}pt)")

            # Check body overflow against containing green frame if present
            for frame_nm in ("研读｜原文框", "品读｜原文框"):
                try:
                    fr_sh = sld.Shapes.Item(frame_nm)
                    fr_rc = _rect(fr_sh)
                    b_ir = _ink_rect(b_sh)
                    if b_ir and (b_ir[3] > fr_rc[3] - 10.0 or b_ir[1] < fr_rc[1] + 8.0):
                        err(p_idx, "正文溢出底框", f"{b_sh.Name!r} 墨迹上下界 ({b_ir[1]:.1f}..{b_ir[3]:.1f}) 逼近或超出 {frame_nm} ({fr_rc[1]:.1f}..{fr_rc[3]:.1f})")
                    # Check callout riding on top border of green frame
                    for c_sh in callout_shapes:
                        c_ir = _ink_rect(c_sh) or _rect(c_sh)
                        if abs(c_ir[3] - fr_rc[1]) < 14.0 or (c_ir[1] < fr_rc[1] + 10.0 < c_ir[3]):
                            warn(p_idx, "花字骑框边", f"{c_sh.Name!r} 骑在 {frame_nm} 上边框线上")
                except Exception:
                    pass

        # 4. Right-column definitions overflow check & wide board imbalance check
        try:
            def_board = sld.Shapes.Item("研读｜词义板")
            def_sh = sld.Shapes.Item("研读｜释义")
            db_rc = _rect(def_board)
            d_ir = _ink_rect(def_sh)
            if d_ir and d_ir[3] > db_rc[3] - 14.0:
                err(p_idx, "词义溢出右板", f"右栏词义墨迹底边 ({d_ir[3]:.1f}pt) 超出词义板安全下界 ({db_rc[3]-14.0:.1f}pt)")
        except Exception:
            pass

        for bd_sh in board_shapes:
            bd_rc = _rect(bd_sh)
            bd_w = bd_rc[2] - bd_rc[0]
            sub_txts = [s for s in _walk_shapes([bd_sh]) if _shape_text(s).strip()]
            for st in sub_txts:
                sir = _ink_rect(st)
                if not sir:
                    continue
                if sir[3] > bd_rc[3] - 3.0 or sir[2] > bd_rc[2] + 2.0:
                    err(p_idx, "板内文字溢出", f"{bd_sh.Name!r} 内文字超出板体边界")
                # Detect half-empty wide horizontal strip boards (like blue_dashed or item36 on short single-line text)
                lines_st = _line_ink_rects(st)
                if bd_w >= 480.0 and len(lines_st) == 1:
                    ink_w = sir[2] - sir[0]
                    left_gap = sir[0] - bd_rc[0]
                    right_gap = bd_rc[2] - sir[2]
                    if ink_w < bd_w * 0.62 and right_gap > left_gap * 2.2 and right_gap > 140.0:
                        err(p_idx, "横条板右空失衡", f"{bd_sh.Name!r} 框宽 {bd_w:.0f}pt 但单行文字仅宽 {ink_w:.0f}pt 且偏左（左空 {left_gap:.0f}pt / 右空 {right_gap:.0f}pt），板宽应随字收缩或文字居中")

        for mt_sh in meta_text_shapes:
            mt_ir = _ink_rect(mt_sh)
            if not mt_ir:
                continue
            for c_sh in callout_shapes:
                c_ir = _ink_rect(c_sh) or _rect(c_sh)
                iw, ih = _intersect(c_ir, mt_ir)
                if iw > 2.5 and ih > 2.5:
                    err(p_idx, "花字压标题或出处", f"{c_sh.Name!r} 压盖 {mt_sh.Name!r}（{_shape_text(mt_sh).strip()[:16]}）({iw:.1f}×{ih:.1f}pt)")

        # 5. Fulltext -> Reading line stability & citation persistence check
        if p_idx == 2 and body_shapes:
            b0 = body_shapes[0]
            lns0 = [(round(box[0], 1), round(box[1], 1), t) for _, t, box in _line_ink_rects(b0)]
            fulltext_baseline = (_shape_text(b0).strip(), lns0, has_citation)
        elif p_idx > 2 and body_shapes and any((sh.Name or "").startswith("通读") for sh in all_shapes):
            b_cur = body_shapes[0]
            if fulltext_baseline and _shape_text(b_cur).strip() == fulltext_baseline[0]:
                lns_cur = [(round(box[0], 1), round(box[1], 1), t) for _, t, box in _line_ink_rects(b_cur)]
                if [x[2] for x in lns_cur] != [x[2] for x in fulltext_baseline[1]]:
                    err(p_idx, "通读跨页跳行", "古文通读页与第 2 页首次全文折行字序不一致")
                if fulltext_baseline[2] and not has_citation:
                    err(p_idx, "通读丢失出处", "第 2 页首次全文含页脚出处，但本通读页丢失了出处")

        # 6. Track third-section appreciation frame consistency
        if has_appreciation_banner and body_shapes:
            appreciation_modes.append((p_idx, has_appreciation_green_frame))

        # 7. Summary upper vs lower left-edge alignment check
        try:
            u_sh = sld.Shapes.Item("总结｜文言知识")
            l_sh = sld.Shapes.Item("总结｜品读收获")
            u_lines = _line_ink_rects(u_sh)
            l_lines = _line_ink_rects(l_sh)
            if u_lines and l_lines:
                u_left = u_lines[0][2][0]
                if len(l_lines) == 1:
                    l_left = float(l_sh.Left + l_sh.TextFrame2.MarginLeft + l_sh.TextFrame2.TextRange.ParagraphFormat.LeftIndent)
                    if abs(u_left - l_left) > 4.0:
                        err(p_idx, "总结上下栏左界未齐", f"总结上栏左界 X={u_left:.1f}pt，下栏正文左界 X={l_left:.1f}pt（偏差 {l_left - u_left:.1f}pt）")
                else:
                    # Multi-line lower takeaway: continuation line (line 2) returns to left margin aligned with upper column
                    l_cont_left = l_lines[1][2][0]
                    if abs(u_left - l_cont_left) > 4.0:
                        err(p_idx, "总结上下栏左界未齐", f"总结上栏左界 X={u_left:.1f}pt，下栏续行左界 X={l_cont_left:.1f}pt（偏差 {l_cont_left - u_left:.1f}pt）")
        except Exception:
            pass

    # Check appreciation frame flickering across the third section
    if len({m for _, m in appreciation_modes}) > 1:
        pages_framed = [p for p, m in appreciation_modes if m]
        pages_unframed = [p for p, m in appreciation_modes if not m]
        err(
            pages_framed[0],
            "品读底板闪跳",
            f"第三环节连续品读页混用了两套底板：带绿框页 {pages_framed} vs 无绿框大卷轴页 {pages_unframed}，翻页时背景框与篇名出处忽隐忽现",
        )

    return {
        "slides": deck.Slides.Count,
        "passed": len(errors) == 0,
        "error_count": len(errors),
        "warning_count": len(warnings),
        "errors": errors,
        "warnings": warnings,
    }


def audit_pptx_file(pptx_path: Path) -> dict:
    import win32com.client
    app = win32com.client.Dispatch("PowerPoint.Application")
    deck = app.Presentations.Open(str(pptx_path.resolve()), -1, 0, 0)
    try:
        rep = audit_open_deck(deck)
        rep["pptx"] = str(pptx_path.resolve())
        return rep
    finally:
        deck.Close()


def main():
    p = argparse.ArgumentParser()
    p.add_argument("pptx", type=Path)
    p.add_argument("--report", type=Path)
    args = p.parse_args()
    rep = audit_pptx_file(args.pptx)
    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(rep, ensure_ascii=False, indent=2), encoding="utf-8")
    status = "通过" if rep["passed"] else "不通过"
    print(f"[COM几何体检] {status}｜{rep['slides']} 页｜{rep['error_count']} 错误｜{rep['warning_count']} 提醒")
    for e in rep["errors"]:
        print(f"  [错误] P{e['page']:02d} · {e['code']}：{e['message']}")
    for w in rep["warnings"]:
        print(f"  [提醒] P{w['page']:02d} · {w['code']}：{w['message']}")
    sys.exit(0 if rep["passed"] else 1)


if __name__ == "__main__":
    main()
