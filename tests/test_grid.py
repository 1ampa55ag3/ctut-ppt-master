import sys
from pathlib import Path
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import grid, layout_guard, outline_v2


class GridTests(unittest.TestCase):
    def page(self, root):
        return {
            "purpose": "compose",
            "title": "进度",
            "source": "项目计划",
            "banner": "分阶段交付",
            "grid": root,
        }

    def panel(self):
        return {
            "kind": "numbers",
            "items": [{"label": "人数", "value": 32, "unit": "人", "note": "到岗人数"}],
        }

    def test_nested_and_mirrored(self):
        item = self.panel()
        for margin in (479425, 304800):
            page = self.page({"rows": [item, {"cols": [dict(item, weight=2), item]}]})
            spec = outline_v2.normalize_validate_outline({"slides": [page]}, strict=True)[0]["slides"][0]
            spec["_guide_margin"] = margin
            plans, src = grid.plan(spec, 673200)
            self.assertEqual(len(plans), 3)
            wide, narrow = [b for p, b in plans[1:]]
            self.assertGreater(wide.w, narrow.w)
            self.assertLess(wide.x + wide.w, narrow.x)
            self.assertEqual(round((narrow.x + narrow.w) * 12700), layout_guard.PAGE_W - margin)
            self.assertLess(narrow.y + narrow.h, src.y)

    def test_reject_invalid_fields_and_capacity(self):
        for root in [
            {"rows": []},
            {"cols": [self.panel()], "rows": []},
            dict(self.panel(), weight=-1),
            dict(self.panel(), fill="red"),
            {
                "kind": "gantt",
                "periods": ["甲", "乙"],
                "items": [{"label": "试点", "start": 2, "end": 1, "owner": "运营"}],
            },
            {"kind": "bad"},
        ]:
            with self.assertRaises(ValueError):
                outline_v2.normalize_validate_outline({"slides": [self.page(root)]}, strict=True)
        with self.assertRaises(ValueError):
            grid.plan(self.page({"rows": [self.panel() for _ in range(7)]}), 673200)

    def test_real_export_preserves_component_contents_and_order(self):
        import generate
        from pptx import Presentation
        import json
        import tempfile
        from unittest.mock import patch

        root = {
            "rows": [
                self.panel(),
                {
                    "cols": [
                        {
                            "kind": "column",
                            "title": "数量",
                            "unit": "件",
                            "categories": ["甲", "乙", "丙"],
                            "values": [3, 4, 5],
                        },
                        {
                            "kind": "cards",
                            "items": [
                                {
                                    "title": "用量",
                                    "points": [{"label": "核对", "text": "查验后台明细。"}],
                                }
                            ],
                        },
                    ]
                },
            ]
        }
        with tempfile.TemporaryDirectory() as work, patch.object(generate, "log"):
            spec = Path(work) / "outline.json"
            spec.write_text(json.dumps({"slides": [self.page(root)]}), encoding="utf-8")
            for code in ("A", "B"):
                file = Path(work) / (code + ".pptx")
                generate.generate(code, None, spec, file, allow_low_density=True)
                slide = Presentation(file).slides[0]
                chart = next(s for s in slide.shapes if s.has_chart)
                card = next(s for s in slide.shapes if s.name.startswith("卡片边框"))
                self.assertEqual(list(chart.chart.series[0].values), [3, 4, 5])
                self.assertLess(chart.left + chart.width, card.left)
                self.assertLessEqual(abs(chart.top + chart.height - card.top - card.height), 1)
                self.assertEqual(layout_guard.validate_branded_deck(file, code), [])

    def test_chart_validation_and_images(self):
        invalid = [
            {
                "kind": "chart",
                "chart": {
                    "type": "bar",
                    "title": "数量",
                    "categories": ["甲", "乙"],
                    "series": [{"name": "件", "values": [3]}],
                },
            },
            {"kind": "honors", "items": [{"label": "奖名"}]},
            {"kind": "screenshot", "src": "missing.png", "items": [{"label": "位置", "text": "描述"}]},
            {
                "kind": "ranking",
                "unit": "万",
                "title": "对标",
                "items": [{"label": "地区", "value": -1}],
            },
            {"kind": "tracks", "periods": ["甲", "乙"], "items": [{"label": "准备", "cells": ["交付"]}]},
        ]
        for root in invalid:
            with self.subTest(root=root), self.assertRaises(ValueError):
                outline_v2.normalize_validate_outline({"slides": [self.page(root)]}, strict=True)
