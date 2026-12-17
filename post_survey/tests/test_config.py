import os
import unittest
from unittest.mock import patch

from config import ConfigurationError, load_settings


class AmbassadorConfigurationTests(unittest.TestCase):
    @patch.dict(
        os.environ,
        {
            "POST_SURVEY_URL": "https://example.com/",
            "AMBASSADOR_NAME": "Test Ambassador",
            "AMBASSADOR_EMAIL": "test@example.com",
            "AMBASSADOR_GID": "GID-123",
        },
    )
    def test_rejects_non_numeric_ambassador_gid(self):
        with self.assertRaisesRegex(ConfigurationError, "digits only"):
            load_settings()


if __name__ == "__main__":
    unittest.main()
