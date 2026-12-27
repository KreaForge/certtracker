import json
import os
import unittest

import _env
import ct_core as core


class AutoScale(unittest.TestCase):
    def test_big_4k_at_100_percent_gets_extra_scale(self):
        # 34" 4K: 3840 px по ширине ~ 800 мм, Windows на 100% -> интерфейс мелкий
        self.assertGreaterEqual(core.auto_ui_scale(3840, 800, 1.0), 1.25)

    def test_windows_scaling_already_matches_density(self):
        # 14" Full HD (~310 мм) при 150%: Windows уже увеличил -> добавки нет
        self.assertEqual(core.auto_ui_scale(1920, 310, 1.5), 1.0)
        self.assertEqual(core.auto_ui_scale(1920, 527, 1.0), 1.0)      # 24" FHD на 100%

    def test_bad_edid_is_ignored(self):
        self.assertEqual(core.auto_ui_scale(1920, 0, 1.0), 1.0)
        self.assertEqual(core.auto_ui_scale(1920, 5, 1.0), 1.0)         # проектор «5 мм»
        self.assertEqual(core.auto_ui_scale(0, 300, 1.0), 1.0)
        self.assertEqual(core.auto_ui_scale(1920, 300, 0), 1.0)

    def test_never_above_limit(self):
        self.assertLessEqual(core.auto_ui_scale(3840, 300, 1.0), 1.5)

    def test_default_is_100_percent(self):
        self.assertEqual(core.DEFAULT_CONFIG["ui_scale"], "1.0")
        self.assertEqual(core.resolve_ui_scale(core.DEFAULT_CONFIG["ui_scale"], 1.5), 1.0)

    def test_resolve(self):
        self.assertEqual(core.resolve_ui_scale("auto", 1.5), 1.5)
        self.assertEqual(core.resolve_ui_scale("", 1.25), 1.25)
        self.assertEqual(core.resolve_ui_scale("1.5", 1.0), 1.5)
        self.assertEqual(core.resolve_ui_scale("1,25", 1.0), 1.25)
        self.assertEqual(core.resolve_ui_scale("мусор", 1.5), 1.0)
        self.assertEqual(core.resolve_ui_scale("99"), 2.5)


class Cleanup(unittest.TestCase):
    """Все удаления выполняются только внутри временной папки теста."""

    def _tree(self, name):
        root = os.path.join(_env.DATA, name, "AI", "CertTracker")
        os.makedirs(os.path.join(root, "sub"))
        with open(os.path.join(root, "a.txt"), "w") as f:
            f.write("x")
        return root

    def test_remove_and_empty_parent(self):
        root = self._tree("c1")
        parent = os.path.dirname(root)
        job = os.path.join(_env.DATA, "job1.json")
        with open(job, "w") as f:
            json.dump({"remove": [root], "remove_if_empty": [parent]}, f)
        core.run_cleanup(job, tries=2, delay=0, first_wait=0)
        self.assertFalse(os.path.exists(root))
        self.assertFalse(os.path.exists(parent))
        self.assertFalse(os.path.exists(job))

    def test_non_empty_parent_is_kept(self):
        root = self._tree("c2")
        parent = os.path.dirname(root)
        other = os.path.join(parent, "чужое.txt")
        with open(other, "w") as f:
            f.write("не трогать")
        job = os.path.join(_env.DATA, "job2.json")
        with open(job, "w") as f:
            json.dump({"remove": [root], "remove_if_empty": [parent]}, f)
        core.run_cleanup(job, tries=1, delay=0, first_wait=0)
        self.assertFalse(os.path.exists(root))
        self.assertTrue(os.path.exists(other))

    def test_safety_check_rejects_top_level_paths(self):
        """Проверяется только решение «можно ли удалять»: ничего не удаляется."""
        for bad in ("/", "C:\\", "/home", "D:/"):
            self.assertFalse(core._safe_target(bad), bad)
        self.assertTrue(core._safe_target("C:\\AI\\CertTracker"))
        self.assertTrue(core._safe_target("/tmp/x/y"))


if __name__ == "__main__":
    unittest.main()
