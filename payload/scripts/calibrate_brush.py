"""Measure native PowerPoint glyphs and brushes using temporary raster exports."""
import argparse
import json
import tempfile
from pathlib import Path

import numpy as np
from PIL import Image

import render_lesson as render
from study_group import MATERIAL, quiet_powerpoint


def pixel_bounds(path, color):
    pixels = np.asarray(Image.open(path).convert('RGB')).astype(int)
    if color == 'black':
        mask = pixels.max(axis=2) < 120
    else:
        mask = (pixels[:, :, 0] - pixels[:, :, 2] > 20) & (pixels[:, :, 1] - pixels[:, :, 2] > 8)
    rows = np.flatnonzero(mask.any(axis=1))
    groups = np.split(rows, np.flatnonzero(np.diff(rows) > 1) + 1)
    return [tuple(int(value) for value in (np.flatnonzero(mask[group].any(axis=0))[0], group[0],
            np.flatnonzero(mask[group].any(axis=0))[-1] + 1, group[-1] + 1))
            for group in groups if len(group)]


def assert_measurement(sample):
    if len(sample['ink_px']) != 2 or len(sample['brush_px']) != 2:
        raise AssertionError(f"预期两行文字与两条刷条，实际得到 {sample['font_size']}pt / {sample['line_multiple']}x")
    for index, (ink, brush) in enumerate(zip(sample['ink_px'], sample['brush_px'])):
        left_clearance = ink[0] - brush[0]
        right_clearance = brush[2] - ink[2]
        top_clearance = ink[1] - brush[1]
        bottom_clearance = brush[3] - ink[3]
        center_error = (brush[1] + brush[3] - ink[1] - ink[3]) / 2
        height_ratio = (brush[3] - brush[1]) / 3 / sample['font_size']
        if min(left_clearance, right_clearance, top_clearance, bottom_clearance) <= 0:
            raise AssertionError(f"第{index + 1}行刷条未完整包住字墨：{sample}")
        if abs(center_error) > 2:
            raise AssertionError(f"第{index + 1}行刷条中心误差超过2px：{sample}")
        if not 1.22 <= height_ratio <= 1.28:
            raise AssertionError(f"刷条高度未达到1.22–1.28倍字号：{sample}")
        if abs(left_clearance - right_clearance) > 4:
            raise AssertionError(f"刷条左右包边差超过4px：{sample}")


def calibrate(measure_only=False):
    results = []
    root = Path(__file__).resolve().parents[1]
    with tempfile.TemporaryDirectory(prefix='brush-calibration-', dir=root) as folder, quiet_powerpoint() as app:
        deck = app.Presentations.Add(0)
        material = None
        try:
            material = app.Presentations.Open(str(MATERIAL), -1, 0, 0)
            deck.PageSetup.SlideWidth, deck.PageSetup.SlideHeight = 720, 270
            for size in (22, 24, 28, 30, 32):
                for ratio in (1.3, 1.4, 1.5):
                    render.clear_render_caches()
                    slide = deck.Slides.Add(deck.Slides.Count + 1, 12)
                    slide.FollowMasterBackground = 0
                    slide.Background.Fill.Solid()
                    slide.Background.Fill.ForeColor.RGB = 0xFFFFFF
                    body = slide.Shapes.AddTextbox(1, 100, 60, size * 8.5, 180)
                    text = '\u8377\u6897\u76f4\u7acb\u6a2a\u65ad\u6709\u4e1d' * 2
                    render.set_text_box(body, text, size=size, line_multiple=ratio, color=0)
                    export = Path(folder) / 'sample.png'
                    slide.Export(str(export), 'PNG', 2160, 810)
                    ink = pixel_bounds(export, 'black')
                    chars = render.characters(body)
                    metrics = []
                    for offset in (0, 8):
                        glyph = chars(offset + 1, 1)
                        metrics.append({'top': float(glyph.BoundTop), 'height': float(glyph.BoundHeight)})
                    if not measure_only:
                        render.apply_marks(slide, material, body, [text])
                        body.Visible = 0
                        slide.Export(str(export), 'PNG', 2160, 810)
                        brush = pixel_bounds(export, 'orange')
                        body.Visible = -1
                        slide.Export(str(export), 'PNG', 2160, 810)
                        if len(ink) != len(brush):
                            raise AssertionError((size, ratio, ink, brush))
                    else:
                        brush = []
                    sample = {'font_size': size, 'line_multiple': ratio, 'glyph_metrics': metrics,
                              'ink_px': ink, 'brush_px': brush,
                              'ink_center_offset_pt': [round((box[1] + box[3]) / 6 - metric['top'], 4)
                                                       for box, metric in zip(ink, metrics)]}
                    if brush:
                        sample['center_errors_px'] = [round((back[1] + back[3] - front[1] - front[3]) / 2, 3)
                                                      for front, back in zip(ink, brush)]
                        sample['height_ratios'] = [round((box[3] - box[1]) / 3 / size, 4) for box in brush]
                        sample['vertical_clearances_px'] = [[front[1] - back[1], back[3] - front[3]]
                                                            for front, back in zip(ink, brush)]
                        sample['horizontal_clearances_px'] = [[front[0] - back[0], back[2] - front[2]]
                                                              for front, back in zip(ink, brush)]
                        assert_measurement(sample)
                    results.append(sample)
            deck.SaveAs(str(Path(folder) / 'calibration.pptx'), 24)
        finally:
            deck.Saved = -1
            deck.Close()
            if material is not None:
                material.Close()
    return results


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--measure-only', action='store_true')
    parser.add_argument('--report', type=Path, required=True)
    args = parser.parse_args()
    root = Path(__file__).resolve().parents[1]
    report_path = args.report.resolve()
    if not report_path.is_relative_to(root):
        parser.error('--report 必须位于项目目录内')
    results = calibrate(args.measure_only)
    report_path.write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding='utf-8')
    for sample in results:
        print(sample['font_size'], sample['line_multiple'], sample['ink_center_offset_pt'],
              sample.get('center_errors_px'), sample.get('height_ratios'))


if __name__ == '__main__':
    main()
