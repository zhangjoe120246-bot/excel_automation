from pathlib import Path
import shutil
import unittest

from app.output_utils import build_output_filename, build_unique_output_path, sanitize_filename


class OutputUtilsTests(unittest.TestCase):
    def setUp(self) -> None:
        self.work_dir = Path("output") / "test_work" / self._testMethodName
        shutil.rmtree(self.work_dir, ignore_errors=True)
        self.work_dir.mkdir(parents=True, exist_ok=True)

    def tearDown(self) -> None:
        shutil.rmtree(self.work_dir, ignore_errors=True)

    def test_sanitize_filename_removes_invalid_characters(self) -> None:
        self.assertEqual(sanitize_filename(" ACME / West? Co. "), "ACME__West_Co")

    def test_sanitize_filename_falls_back_to_customer(self) -> None:
        self.assertEqual(sanitize_filename(" /?. "), "customer")

    def test_build_output_filename_normalizes_extension(self) -> None:
        self.assertEqual(build_output_filename("Acme Trading", "apple", ".pdf"), "Acme_Trading_apple_quotation.pdf")

    def test_build_unique_output_path_adds_incrementing_suffix(self) -> None:
        first_path = self.work_dir / "quote.xlsx"
        first_path.write_text("existing", encoding="utf-8")

        unique_path = build_unique_output_path(self.work_dir, "quote.xlsx")

        self.assertEqual(unique_path.name, "quote_01.xlsx")


if __name__ == "__main__":
    unittest.main()
