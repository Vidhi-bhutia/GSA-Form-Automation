import tempfile
import unittest
from pathlib import Path

from tracking import SubmissionStore


class SubmissionTrackingTests(unittest.TestCase):
    def test_save_and_read_status_from_sqlite(self):
        with tempfile.TemporaryDirectory() as temporary:
            path = Path(temporary) / "test.db"
            with SubmissionStore(path) as store:
                record = {
                    "Serial Number": 1,
                    "Excel Row Number": 3,
                    "Email": "alex@example.com",
                    "Submission Status": "FAILED",
                    "Submission Timestamp": "2026-12-17T14:00:00+05:30",
                }
                store.save("3:alex@example.com", record)
                self.assertEqual(store.status_for_email("ALEX@example.com"), {"FAILED"})
                self.assertEqual(store.records(), [record])
                record["Submission Status"] = "SUCCESS"
                store.save("3:alex@example.com", record)
                self.assertEqual(store.status_for_email("alex@example.com"), {"SUCCESS"})
                self.assertEqual(len(store.records()), 1)


if __name__ == "__main__":
    unittest.main()
