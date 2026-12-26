import unittest
import _env  # noqa: F401
import ct_theme as th


class ThemeTests(unittest.TestCase):
    def test_palettes_have_same_keys(self):
        self.assertEqual(set(th.PALETTES["light"]), set(th.PALETTES["dark"]))

    def test_switching(self):
        th.set_theme("dark")
        self.assertTrue(th.is_dark())
        dark_text = th.T("text")
        th.set_theme("light")
        self.assertFalse(th.is_dark())
        self.assertNotEqual(dark_text, th.T("text"))

    def test_resolve(self):
        self.assertEqual(th.resolve("dark"), "dark")
        self.assertEqual(th.resolve("light"), "light")
        self.assertEqual(th.resolve("мусор"), "light")
        self.assertIn(th.resolve("auto"), ("light", "dark"))

    def test_dark_css_replaces_light_colors(self):
        css = "QWidget {\n    color: #1F2430;\n    background: #FFFFFF;\n}"
        out = th.dark_css(css)
        self.assertNotEqual(out, css)
        self.assertNotIn("#FFFFFF", out)
        self.assertNotIn("#1F2430", out)


if __name__ == "__main__":
    unittest.main()
