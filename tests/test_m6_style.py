import sys
import unittest

ROOT = __import__("pathlib").Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

from m6_style import parse_style, write_style


class M6StyleTests(unittest.TestCase):
    def test_writer_is_deterministic_and_orders_selectors_and_properties(self):
        style = {
            "grid.body": {"font-color": "#123456", "font-size": 12.26, "border-width": 1.26, "x": 1.236},
            "toc": {"gap-y": 2.346, "gap-x": 1.234},
            "frame": {"margin-top": 0.126, "margin-left": 1.234},
            "grid.card": {"radius": 0.12345, "fill": "#ABCDEF", "w": 3.456},
            "grid": {"gap-y": 2.346, "h": 4.567},
        }

        output = write_style(style)

        self.assertLess(output.index("frame {"), output.index("grid {"))
        self.assertLess(output.index("toc {"), output.index("grid {"))
        self.assertLess(output.index("grid {"), output.index("grid.card {"))
        self.assertLess(output.index("grid.card {"), output.index("grid.body {"))
        self.assertLess(output.index("x:"), output.index("font-size:"))
        self.assertLess(output.index("font-size:"), output.index("font-color:"))
        self.assertIn("margin-left: 1.23cm;", output)
        self.assertIn("margin-top: 0.13cm;", output)
        self.assertIn("w: 3.46cm;", output)
        self.assertIn("h: 4.57cm;", output)
        self.assertIn("gap-x: 1.23cm;", output)
        self.assertIn("gap-y: 2.35cm;", output)
        self.assertIn("radius: 0.123;", output)
        self.assertIn("font-size: 12.5pt;", output)
        self.assertIn("border-width: 1.3pt;", output)
        self.assertEqual(output, write_style(style))

    def test_parser_writer_round_trip_preserves_typed_values(self):
        style = {
            "frame": {"margin-left": 1.23, "margin-right": 2.34},
            "cover": {"gap-x": 0.5},
            "cover.title": {
                "x": 1.0,
                "font-name": "Aptos Display",
                "font-size": 24.0,
                "font-bold": True,
                "font-color": "#112233",
                "align": "center",
            },
        }
        self.assertEqual(parse_style(write_style(style)), style)

    def test_theme_color_values_round_trip_for_all_color_properties(self):
        style = {
            "band.band": {"fill": "theme:accent3@0.60"},
            "grid.card": {"border-color": "theme:accent1"},
            "grid.title": {"font-color": "theme:dk2@-0.20"},
        }
        css = write_style(style)
        self.assertIn("fill: theme:accent3@0.60;", css)
        self.assertIn("border-color: theme:accent1;", css)
        self.assertIn("font-color: theme:dk2@-0.20;", css)
        self.assertEqual(parse_style(css), style)

    def test_parser_accepts_whitespace_and_ignores_unknown_selector_and_property(self):
        parsed = parse_style(
            """
              frame   { margin-left : 1.25cm ; future-frame-prop: 4px; }
              future { x: 10cm; }
              cover.title { font-bold : true ; align: right; }
            """
        )
        self.assertEqual(parsed, {
            "frame": {"margin-left": 1.25},
            "cover.title": {"font-bold": True, "align": "right"},
        })

    def test_malformed_blocks_raise_value_error(self):
        malformed = [
            "frame { margin-left: 1cm;",
            "frame margin-left: 1cm; }",
            "frame { margin-left: 1cm; } }",
            "frame { margin-left 1cm; }",
        ]
        for text in malformed:
            with self.subTest(text=text), self.assertRaises(ValueError):
                parse_style(text)


if __name__ == "__main__":
    unittest.main()
