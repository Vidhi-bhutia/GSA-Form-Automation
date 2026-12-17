import unittest

from form_handler import _label_pattern


class FormHandlerLabelTests(unittest.TestCase):
    def test_slash_in_accessible_label_is_safe_for_playwright_selector(self):
        pattern = _label_pattern("College / University Name")
        self.assertIsNotNone(pattern.fullmatch("College / University Name"))
        self.assertNotIn("/", pattern.pattern)


if __name__ == "__main__":
    unittest.main()
