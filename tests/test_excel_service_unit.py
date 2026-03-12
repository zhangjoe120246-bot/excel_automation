from pathlib import Path
import shutil
import unittest
from unittest.mock import patch

from app import excel_service
from app.exceptions import ExportError


class ExcelServiceUnitTests(unittest.TestCase):
    def setUp(self) -> None:
        self.work_dir = Path("output") / "test_work" / self._testMethodName
        shutil.rmtree(self.work_dir, ignore_errors=True)
        self.work_dir.mkdir(parents=True, exist_ok=True)

    def tearDown(self) -> None:
        shutil.rmtree(self.work_dir, ignore_errors=True)

    def test_bootstrap_assets_copies_resource_template_without_excel_runtime(self) -> None:
        resource_template = self.work_dir / "resource" / "quote_template.xlsx"
        quote_template = self.work_dir / "templates" / "quote_template.xlsx"
        output_dir = self.work_dir / "output"
        resource_template.parent.mkdir(parents=True, exist_ok=True)
        resource_template.write_bytes(b"template-bytes")

        with (
            patch.object(excel_service, "RESOURCE_TEMPLATE_PATH", resource_template),
            patch.object(excel_service, "QUOTE_TEMPLATE_PATH", quote_template),
            patch.object(excel_service, "OUTPUT_DIR", output_dir),
            patch.object(excel_service, "create_quote_template", side_effect=AssertionError("unexpected template creation")),
        ):
            created_paths = excel_service.bootstrap_assets()

        self.assertEqual(created_paths["template"], quote_template)
        self.assertEqual(quote_template.read_bytes(), b"template-bytes")
        self.assertTrue(output_dir.exists())

    def test_create_sample_assets_reuses_existing_sample_when_not_forced(self) -> None:
        sample_path = self.work_dir / "sample.xlsx"
        sample_path.write_text("existing", encoding="utf-8")

        with (
            patch("app.excel_service.bootstrap_assets") as bootstrap_assets,
            patch("app.excel_service.create_sample_input", side_effect=AssertionError("should not recreate sample")),
        ):
            result = excel_service.create_sample_assets(sample_path, force=False)

        bootstrap_assets.assert_called_once_with()
        self.assertEqual(result, sample_path)

    def test_create_sample_assets_recreates_sample_when_forced(self) -> None:
        sample_path = self.work_dir / "sample.xlsx"

        with (
            patch("app.excel_service.bootstrap_assets") as bootstrap_assets,
            patch("app.excel_service.create_sample_input", return_value=sample_path) as create_sample_input,
        ):
            result = excel_service.create_sample_assets(sample_path, force=True)

        bootstrap_assets.assert_called_once_with()
        create_sample_input.assert_called_once_with(sample_path)
        self.assertEqual(result, sample_path)

    def test_has_excel_runtime_reflects_probe_result(self) -> None:
        with patch("app.excel_service._probe_excel_runtime_error", return_value="missing runtime"):
            self.assertFalse(excel_service.has_excel_runtime())

        with patch("app.excel_service._probe_excel_runtime_error", return_value=None):
            self.assertTrue(excel_service.has_excel_runtime())

    def test_ensure_excel_runtime_raises_probe_error(self) -> None:
        with patch("app.excel_service._probe_excel_runtime_error", return_value="runtime unavailable"):
            with self.assertRaisesRegex(ExportError, "runtime unavailable"):
                excel_service.ensure_excel_runtime()


if __name__ == "__main__":
    unittest.main()
