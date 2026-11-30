"""Color/vector-only skin: no replacement navigation or summary tiles."""
from pathlib import Path
import unittest
from unittest.mock import MagicMock, patch
import xml.etree.ElementTree as ET

from tests._streamlit_stub import install
install()
import modules.tactical_theme as theme
import modules.les_enfants_terribles as lit
import mother_base_theme as shared


class TacticalOriginalTests(unittest.TestCase):
    def test_local_assets_and_cache(self):
        theme.tactical_styles.cache_clear()
        css = theme.tactical_styles()
        self.assertIn("data:image/svg+xml;base64,", css)
        self.assertNotIn("__OUTER_HEAVEN_SVG__", css)
        with patch.object(Path, "read_text", side_effect=AssertionError("extra read")):
            self.assertEqual(css, theme.tactical_styles())

    def test_no_sidebar_topbar_or_global_geometry(self):
        css = theme.tactical_styles()
        for token in ("position:fixed", "tactical_navigation", "commandbar", "block-container",
                      "font-size", "font-family", "padding", "margin", "stHorizontalBlock", "stColumn"):
            self.assertNotIn(token, css)
        self.assertFalse(hasattr(theme, "render_tactical_navigation"))
        self.assertFalse(hasattr(theme, "command_bar_html"))

    def test_valid_vector_without_scripts(self):
        root = ET.parse(theme.ASSET_ROOT / "outer_heaven.svg").getroot()
        self.assertEqual(root.attrib["viewBox"], "0 0 800 470")
        self.assertFalse(any(n.tag.rsplit("}", 1)[-1] in {"script", "image", "foreignObject"} for n in root.iter()))

    def test_hero_has_only_decorative_background(self):
        css = theme.tactical_styles()
        self.assertIn(".hero::before", css)
        self.assertIn("pointer-events:none", css)
        self.assertNotIn("min-height", css)
        self.assertNotIn("tactical-hero", css)

    def test_original_cards_render_once_inside_expander(self):
        fake = MagicMock()
        fake.columns.side_effect = lambda count: [MagicMock() for _ in range(count)]
        rows = [dict(HOJA=name, ESTADO="OK", TIPO="ALEPH", LINEAS=10, DETALLE="OK")
                for name in ("CATALOGO", "STOCK", "SWA", "FARMA")]
        with patch.object(lit, "st", fake):
            lit.render_database_health(dict(online=True, rows=rows, error_count=0))
        fake.expander.assert_called_once_with("Ver las 4 hojas y su diagnóstico completo")
        html = "\n".join(str(c.args[0]) for c in fake.markdown.call_args_list)
        self.assertEqual(html.count('class="source-card '), 4)
        self.assertNotIn("tactical-source-count", html)

    def test_alert_remains_outside_collapsed_detail(self):
        fake = MagicMock()
        fake.columns.side_effect = lambda count: [MagicMock() for _ in range(count)]
        row = dict(HOJA="FARMA", ESTADO="ERROR", TIPO="ALEPH", LINEAS=0, DETALLE="Actualizar FARMA")
        with patch.object(lit, "st", fake):
            lit.render_database_health(dict(online=False, rows=[row], error_count=1))
        fake.error.assert_called_once()
        self.assertIn("1 hojas", fake.error.call_args.args[0])
        calls = [call[0] for call in fake.mock_calls]
        self.assertLess(calls.index("error"), calls.index("expander"))

    def test_palette_injected_after_legacy_styles(self):
        fake = MagicMock()
        with patch.object(shared, "st", fake):
            shared.inject_mother_base_theme()
        self.assertEqual(fake.markdown.call_args.args[0], theme.tactical_styles())


if __name__ == "__main__":
    unittest.main()
