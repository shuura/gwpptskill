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


def _table_metrics(tbl_sh):
    """Safely extract (rect, col_widths, header_tuple, row_heights) from a native PowerPoint table shape."""
    try:
        tbl = tbl_sh.Table
        n_rows = int(tbl.Rows.Count)
        n_cols = int(tbl.Columns.Count)
        rc = _rect(tbl_sh)
        col_ws = [round(float(tbl.Columns.Item(c).Width), 2) for c in range(1, n_cols + 1)]
        row_hs = [round(float(tbl.Rows.Item(r).Height), 2) for r in range(1, n_rows + 1)]
        hdr = tuple(_shape_text(tbl.Cell(1, c).Shape).strip() for c in range(1, n_cols + 1)) if n_rows >= 1 else ()
        return rc, col_ws, hdr, row_hs
    except Exception:
        return None


def _max_rect_drift(a, b):
    return max(abs(float(x) - float(y)) for x, y in zip(a, b))


def _first_font_size(sh):
    try:
        return float(sh.TextFrame2.TextRange.Font.Size)
    except Exception:
        return None


def audit_open_deck(deck) -> dict:
    errors = []
    warnings = []

    def err(page, code, msg):
        errors.append({"page": page, "code": code, "message": msg})

    def warn(page, code, msg):
        warnings.append({"page": page, "code": code, "message": msg})

    fulltext_baseline = None  # (plain_text, [(round_l, round_t, line_txt)], has_citation)
    appreciation_modes = []   # [(page, has_green_frame)]

    # Cross-slide continuity trackers (Check 8: video-keyframe stability)
    chrome_baseline = {}      # role ('bg'|'banner'|'title') -> (page, rect)
    ft_anchor_baseline = {}   # shape_name -> (page, text, (left, top))
    split_frame_baseline = None  # (page, rect, cite_xy_or_None)
    wide_frame_baselines = {}    # has_bottom_board -> (page, rect, cite_xy_or_None)
    prev_split_state = None   # (orig_text, defs_text, defs_fsz, first_line_top)
    prev_char_state = None    # (name_txt, border_rect, {cap_idx: rect})
    prev_badge_state = None   # {badge_idx: (txt, rect)}
    prev_numlist_state = None # (outer_rect, title_txt, {dot_nm: rect})
    prev_table_state = None   # (rect, col_ws, hdr, row_hs, frame_rect_or_None)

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

            # Bottom board vs body glyph ink overlap (require clean gap, never cramped/overlapping)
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
                if not bd_sh.Name.startswith("板子｜序号正文｜") and bd_w >= 480.0 and len(lines_st) == 1:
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
            for bd_sh in board_shapes:
                bd_rc = _rect(bd_sh)
                iw, ih = _intersect(bd_rc, mt_ir)
                if iw > 2.5 and ih > 2.5:
                    err(p_idx, "板书压标题或出处", f"{bd_sh.Name!r} 压盖 {mt_sh.Name!r}（{_shape_text(mt_sh).strip()[:16]}）({iw:.1f}×{ih:.1f}pt)")

        # 4b. Viewpoint dashed card overlap check against metadata (title/author/citation) and body text
        for vc_sh in top_shapes:
            vc_nm = vc_sh.Name or ""
            if not vc_nm.startswith("主题标签｜观点卡｜"):
                continue
            vc_rc = _rect(vc_sh)
            for tgt_sh in meta_text_shapes + body_shapes:
                t_ir = _ink_rect(tgt_sh)
                if not t_ir:
                    continue
                iw, ih = _intersect(vc_rc, t_ir)
                if iw > 2.0 and ih > 2.0:
                    err(p_idx, "标签压标题或正文", f"{vc_nm!r} 压盖 {tgt_sh.Name!r}（{_shape_text(tgt_sh).strip()[:16]}）({iw:.1f}×{ih:.1f}pt)")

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

        # 8. Cross-slide visual continuity checks (video-keyframe stability)
        by_name = {}
        for sh in top_shapes:
            nm = sh.Name or ""
            if nm and nm not in by_name:
                by_name[nm] = sh

        # 8a. Chrome drift (background / section banner / banner title <= 1.0pt)
        for sh in top_shapes:
            nm = sh.Name or ""
            role = None
            if nm.endswith(("｜背景", "｜卷轴背景", "｜方框背景")):
                role = "bg"
            elif nm.endswith("｜横幅") or nm == "通读｜环节横幅":
                role = "banner"
            elif nm.endswith("｜标题") and nm != "板子｜徽章标题":
                role = "title"
            if role is None:
                continue
            rc = _rect(sh)
            if role not in chrome_baseline:
                chrome_baseline[role] = (p_idx, rc)
            else:
                bp, brc = chrome_baseline[role]
                drift = _max_rect_drift(rc, brc)
                if drift > 1.0:
                    err(p_idx, "横幅或背景跳动", f"{nm!r} 相对 P{bp:02d} 偏移 {drift:.1f}pt（{tuple(round(v,1) for v in brc)} → {tuple(round(v,1) for v in rc)}）")

        # 8a2. Bamboo ornament belongs ONLY on fulltext slides (never on 通读/研读/品读 with a section banner)
        has_section_banner = any(
            (sh.Name or "").endswith("｜横幅") or (sh.Name or "") == "通读｜环节横幅"
            for sh in top_shapes
        )
        if has_section_banner and "全文｜竹叶" in by_name:
            err(p_idx, "非全文页残留竹叶", "竹叶仅允许出现在首次全文页，通读/研读/品读页不应包含全文｜竹叶")

        # 8b. Fulltext anchor drift (<= 1.0pt)
        ft_names = ("全文｜篇名", "全文｜作者", "全文｜原文", "全文｜出处", "全文｜竹叶")
        for nm in ft_names:
            sh = by_name.get(nm)
            if sh is None:
                continue
            txt_nm = _shape_text(sh).strip()
            pt_xy = (float(sh.Left), float(sh.Top))
            if nm not in ft_anchor_baseline:
                ft_anchor_baseline[nm] = (p_idx, txt_nm, pt_xy)
            else:
                bp, btxt, bxy = ft_anchor_baseline[nm]
                if nm == "全文｜竹叶" or txt_nm == btxt:
                    drift = max(abs(pt_xy[0] - bxy[0]), abs(pt_xy[1] - bxy[1]))
                    if drift > 1.0:
                        err(p_idx, "全文锚点跳动", f"{nm!r} 相对 P{bp:02d} 偏移 {drift:.1f}pt（({bxy[0]:.1f},{bxy[1]:.1f}) → ({pt_xy[0]:.1f},{pt_xy[1]:.1f})）")

        # 8c. Green frame & citation continuity (study_split & study_wide <= 1.5pt)
        if "研读｜左板" in by_name:
            lfr = _rect(by_name["研读｜左板"])
            cite_xy = None
            if "研读｜出处" in by_name:
                cir = _ink_rect(by_name["研读｜出处"]) or _rect(by_name["研读｜出处"])
                cite_xy = (cir[2], cir[1])
            if split_frame_baseline is None:
                split_frame_baseline = (p_idx, lfr, cite_xy)
            else:
                bp, bfr, bcite = split_frame_baseline
                fdrift = _max_rect_drift(lfr, bfr)
                if fdrift > 1.5:
                    err(p_idx, "底框跨页跳动", f"研读｜左板 相对 P{bp:02d} 偏移 {fdrift:.1f}pt")
                if cite_xy is not None and bcite is not None:
                    cdrift = max(abs(cite_xy[0] - bcite[0]), abs(cite_xy[1] - bcite[1]))
                    if cdrift > 1.5:
                        err(p_idx, "出处跨页跳动", f"研读｜出处 相对 P{bp:02d} 偏移 {cdrift:.1f}pt")

        if "研读｜宽板" in by_name:
            wfr = _rect(by_name["研读｜宽板"])
            has_bot = bool(board_shapes)
            cite_xy = None
            if "研读｜出处" in by_name:
                cir = _ink_rect(by_name["研读｜出处"]) or _rect(by_name["研读｜出处"])
                cite_xy = (cir[2], cir[1])
            if has_bot not in wide_frame_baselines:
                wide_frame_baselines[has_bot] = (p_idx, wfr, cite_xy)
            else:
                bp, bfr, bcite = wide_frame_baselines[has_bot]
                fdrift = _max_rect_drift(wfr, bfr)
                if fdrift > 1.5:
                    err(p_idx, "底框跨页跳动", f"研读｜宽板 相对 P{bp:02d} 偏移 {fdrift:.1f}pt")
                if cite_xy is not None and bcite is not None:
                    cdrift = max(abs(cite_xy[0] - bcite[0]), abs(cite_xy[1] - bcite[1]))
                    if cdrift > 1.5:
                        err(p_idx, "出处跨页跳动", f"研读｜出处 相对 P{bp:02d} 偏移 {cdrift:.1f}pt")

        # 8d. Empty study_split right board & progressive definition font/Y jump check
        if "研读｜词义板" in by_name and "研读｜释义" in by_name:
            def_sh = by_name["研读｜释义"]
            def_txt = _shape_text(def_sh).strip()
            has_syntax = any((sh.Name or "").startswith("板子｜句式") or "句式" in (sh.Name or "") for sh in top_shapes)
            if not def_txt and not has_syntax:
                err(p_idx, "分栏词义板空白", "研读分栏页右栏词义板为空")
            cur_orig = _shape_text(by_name["研读｜原文"]).strip() if "研读｜原文" in by_name else ""
            cur_fsz = _first_font_size(def_sh)
            cur_lns = _line_ink_rects(def_sh)
            cur_top = cur_lns[0][2][1] if cur_lns else None
            if prev_split_state is not None and def_txt and not has_syntax:
                p_orig, p_def, p_fsz, p_top = prev_split_state
                if cur_orig == p_orig and p_def and def_txt.startswith(p_def) and def_txt != p_def:
                    if cur_fsz is not None and p_fsz is not None and abs(cur_fsz - p_fsz) > 0.5:
                        err(p_idx, "释义同板跳字号", f"同板叠加词义时字号从 {p_fsz:.1f}pt 跳至 {cur_fsz:.1f}pt")
                    if cur_top is not None and p_top is not None and abs(cur_top - p_top) > 1.5:
                        err(p_idx, "释义同板跳字号", f"同板叠加词义时首行 Y 从 {p_top:.1f}pt 跳至 {cur_top:.1f}pt")
            prev_split_state = (cur_orig, def_txt, cur_fsz, cur_top)
        else:
            prev_split_state = None

        # 8e. Progressive character capsule board slot stability (<= 1.0pt)
        if "板子｜人物底板" in by_name and "板子｜人物胶囊" in by_name:
            cname = _shape_text(by_name["板子｜人物胶囊"]).strip()
            crect = _rect(by_name["板子｜人物底板"])
            caps = {}
            for nm, sh in by_name.items():
                if nm.startswith("板子｜特质胶囊｜"):
                    caps[nm] = _rect(sh)
            if prev_char_state is not None and prev_char_state[0] == cname and caps:
                _, p_crect, p_caps = prev_char_state
                bdrift = _max_rect_drift(crect, p_crect)
                if bdrift > 1.0:
                    err(p_idx, "组件渐进跳位", f"人物底板「{cname}」相对上一页偏移 {bdrift:.1f}pt")
                for cnm, crc in caps.items():
                    if cnm in p_caps:
                        cdrift = _max_rect_drift(crc, p_caps[cnm])
                        if cdrift > 1.0:
                            err(p_idx, "组件渐进跳位", f"{cnm} 相对上一页偏移 {cdrift:.1f}pt")
            prev_char_state = (cname, crect, caps)
        else:
            prev_char_state = None

        # 8f. Progressive circular badge sequence stability (<= 1.0pt)
        badges = {}
        for nm, sh in by_name.items():
            if nm.startswith("板子｜圆徽章｜"):
                badges[nm] = (_shape_text(sh).strip(), _rect(sh))
        if badges:
            if prev_badge_state is not None:
                for bnm, (btxt, brc) in badges.items():
                    if bnm in prev_badge_state and prev_badge_state[bnm][0] == btxt:
                        bdrift = _max_rect_drift(brc, prev_badge_state[bnm][1])
                        if bdrift > 1.0:
                            err(p_idx, "组件渐进跳位", f"{bnm}（{btxt}）相对上一页偏移 {bdrift:.1f}pt")
            prev_badge_state = badges
        else:
            prev_badge_state = None

        # 8f2. Progressive numbered_list double-layer card & coral dot stability (<= 1.0pt)
        if "板子｜序号外框" in by_name:
            outer_rc = _rect(by_name["板子｜序号外框"])
            title_txt = _shape_text(by_name["板子｜序号标题"]).strip() if "板子｜序号标题" in by_name else ""
            dots = {
                nm: _rect(sh) for nm, sh in by_name.items() if nm.startswith("板子｜序号圆点｜")
            }
            if prev_numlist_state is not None:
                p_outer_rc, p_title_txt, p_dots = prev_numlist_state
                shared_dots = set(dots) & set(p_dots)
                same_card = (title_txt == p_title_txt) and bool(shared_dots or title_txt)
                if same_card:
                    odrift = _max_rect_drift(outer_rc, p_outer_rc)
                    if odrift > 1.0:
                        err(p_idx, "组件渐进跳位", f"序号外框相对上一页偏移 {odrift:.1f}pt")
                    for dnm in sorted(shared_dots):
                        ddrift = _max_rect_drift(dots[dnm], p_dots[dnm])
                        if ddrift > 1.0:
                            err(p_idx, "组件渐进跳位", f"{dnm} 相对上一页偏移 {ddrift:.1f}pt")
            prev_numlist_state = (outer_rc, title_txt, dots)
        else:
            prev_numlist_state = None

        # 8g. Progressive native table column/row & outer frame stability (<= 1.5pt)
        if "课件｜原生表格" in by_name:
            tm = _table_metrics(by_name["课件｜原生表格"])
            frame_rc = _rect(by_name["表格｜外框"]) if "表格｜外框" in by_name else None
            if tm is not None:
                trc, col_ws, hdr, row_hs = tm
                if prev_table_state is not None:
                    p_trc, p_cols, p_hdr, p_rows, p_frame_rc = prev_table_state
                    if hdr and hdr == p_hdr:
                        pos_drift = max(abs(trc[0] - p_trc[0]), abs(trc[1] - p_trc[1]), abs(trc[2] - p_trc[2]))
                        if pos_drift > 1.5:
                            err(p_idx, "表格渐进跳位", f"渐进表格左上或宽度相对上一页偏移 {pos_drift:.1f}pt")
                        if frame_rc is not None and p_frame_rc is not None:
                            if len(row_hs) == len(p_rows):
                                fdrift = _max_rect_drift(frame_rc, p_frame_rc)
                            else:
                                fdrift = max(
                                    abs(frame_rc[0] - p_frame_rc[0]),
                                    abs(frame_rc[1] - p_frame_rc[1]),
                                    abs(frame_rc[2] - p_frame_rc[2]),
                                )
                            if fdrift > 1.5:
                                err(p_idx, "表格渐进跳位", f"表格｜外框相对上一页偏移 {fdrift:.1f}pt")
                        if len(col_ws) == len(p_cols):
                            wdrift = max((abs(a - b) for a, b in zip(col_ws, p_cols)), default=0.0)
                            if wdrift > 1.5:
                                err(p_idx, "表格渐进跳位", f"渐进表格列宽相对上一页变化 {wdrift:.1f}pt")
                        shared_r = min(len(row_hs), len(p_rows))
                        if shared_r >= 1:
                            rdrift = max((abs(row_hs[i] - p_rows[i]) for i in range(shared_r)), default=0.0)
                            if rdrift > 1.5:
                                err(p_idx, "表格渐进跳位", f"渐进表格行高相对上一页变化 {rdrift:.1f}pt")
                prev_table_state = (trc, col_ws, hdr, row_hs, frame_rc)
            else:
                prev_table_state = None
        else:
            prev_table_state = None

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
    from native import saved_copy
    with saved_copy(app, pptx_path) as (deck, _):
        rep = audit_open_deck(deck)
        rep["pptx"] = str(pptx_path.resolve())
        return rep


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
