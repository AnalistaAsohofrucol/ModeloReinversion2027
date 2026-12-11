"""
Unit tests for safe_excel_writer and I/O resilience.
Validates SPEC-IO-01 and SPEC-IO-04:
- Standard successful writes
- Fallback creation on simulated PermissionError (_nuevo.xlsx and timestamped fallback)
- Interactive retry and fallback skipping
- Exception safety (no target corruption or leaked temp files)
- Temporary file cleanup
"""

import io
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

# Ensure src is on sys.path
ROOT_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT_DIR / "src"))

from io_utils import DirectFileWriter, get_fallback_path, safe_excel_writer


class TestSafeExcelWriter(unittest.TestCase):
    def setUp(self):
        self.temp_dir_obj = tempfile.TemporaryDirectory()
        # resolve(): en Windows la carpeta temporal puede venir con nombre corto 8.3
        # (p. ej. PROF~1.EST); safe_excel_writer resuelve al nombre largo.
        self.test_dir = Path(self.temp_dir_obj.name).resolve()

    def tearDown(self):
        self.temp_dir_obj.cleanup()

    def test_standard_successful_write(self):
        """Validates that safe_excel_writer writes content to the target path without errors."""
        target_path = self.test_dir / "reporte.xlsx"

        with safe_excel_writer(target_path, writer_factory=DirectFileWriter) as writer:
            writer.write(b"data-binaria-excel")

        self.assertTrue(target_path.exists())
        self.assertGreater(target_path.stat().st_size, 0)
        self.assertEqual(writer.final_path, target_path)

        # Check that no temporary files remain in the directory
        temp_files = list(self.test_dir.glob(".~tmp_*"))
        self.assertEqual(len(temp_files), 0, f"Temporary files leaked: {temp_files}")

    def test_fallback_on_simulated_permission_error_non_interactive(self):
        """
        Validates that when writing raises PermissionError in a non-interactive session,
        it automatically saves to {stem}_nuevo{suffix} and emits the expected warning.
        """
        target_path = self.test_dir / "05_asignacion_final.xlsx"
        # Pre-create target and lock it by setting read-only mode (0o444)
        target_path.write_bytes(b"contenido-original-bloqueado")
        os.chmod(target_path, 0o444)

        expected_fallback = self.test_dir / "05_asignacion_final_nuevo.xlsx"

        stdout_buf = io.StringIO()
        try:
            with patch("sys.stdin.isatty", return_value=False), patch("sys.stdout", stdout_buf):
                with safe_excel_writer(target_path, fallback=True, writer_factory=DirectFileWriter) as writer:
                    writer.write(b"nuevo-contenido-protegido")

            output = stdout_buf.getvalue()
            self.assertIn("[ALERTA] No se pudo sobrescribir", output)
            self.assertIn("05_asignacion_final.xlsx", output)
            self.assertIn("05_asignacion_final_nuevo.xlsx", output)

            self.assertTrue(expected_fallback.exists())
            self.assertEqual(writer.final_path, expected_fallback)
            self.assertEqual(expected_fallback.read_bytes(), b"nuevo-contenido-protegido")

            # Verify original file content was preserved
            self.assertEqual(target_path.read_bytes(), b"contenido-original-bloqueado")

            # Check temp file cleanup
            temp_files = list(self.test_dir.glob(".~tmp_*"))
            self.assertEqual(len(temp_files), 0)
        finally:
            # Restore write permissions so tearDown can remove it
            os.chmod(target_path, 0o644)

    def test_fallback_with_existing_nuevo_file(self):
        """
        Validates that if {stem}_nuevo.xlsx already exists, safe_excel_writer
        generates a timestamped candidate to prevent collision.
        """
        target_path = self.test_dir / "archivo.xlsx"
        target_path.write_bytes(b"target-original")
        os.chmod(target_path, 0o444)

        nuevo_path = self.test_dir / "archivo_nuevo.xlsx"
        nuevo_path.write_bytes(b"nuevo-anterior")

        stdout_buf = io.StringIO()
        try:
            with patch("sys.stdin.isatty", return_value=False), patch("sys.stdout", stdout_buf):
                with safe_excel_writer(target_path, fallback=True, writer_factory=DirectFileWriter) as writer:
                    writer.write(b"contenido-timestamped")

            self.assertTrue(writer.final_path.exists())
            self.assertNotEqual(writer.final_path, target_path)
            self.assertNotEqual(writer.final_path, nuevo_path)
            self.assertTrue(writer.final_path.name.startswith("archivo_nuevo_"))
            self.assertEqual(writer.final_path.read_bytes(), b"contenido-timestamped")
        finally:
            os.chmod(target_path, 0o644)

    def test_interactive_retry_success(self):
        """
        Validates that in interactive mode (isatty=True), if user is prompted and
        releases the lock (ENTER), retry succeeds writing to the target path.
        """
        target_path = self.test_dir / "interactive_doc.xlsx"
        target_path.write_bytes(b"locked-v1")
        os.chmod(target_path, 0o444)

        stdout_buf = io.StringIO()

        def unlock_and_return_enter(prompt):
            # Simulate user closing Excel / releasing lock when prompted
            os.chmod(target_path, 0o644)
            return ""

        try:
            with patch("sys.stdin.isatty", return_value=True), \
                 patch("builtins.input", side_effect=unlock_and_return_enter), \
                 patch("sys.stdout", stdout_buf):
                with safe_excel_writer(target_path, max_retries=2, writer_factory=DirectFileWriter) as writer:
                    writer.write(b"content-saved-after-unlock")

            self.assertEqual(writer.final_path, target_path)
            self.assertEqual(target_path.read_bytes(), b"content-saved-after-unlock")
        finally:
            os.chmod(target_path, 0o644)

    def test_interactive_skip_to_fallback(self):
        """
        Validates that in interactive mode, entering 's' skips retrying
        and immediately publishes to the fallback path.
        """
        target_path = self.test_dir / "skip_doc.xlsx"
        target_path.write_bytes(b"locked")
        os.chmod(target_path, 0o444)

        expected_fallback = self.test_dir / "skip_doc_nuevo.xlsx"
        stdout_buf = io.StringIO()

        try:
            with patch("sys.stdin.isatty", return_value=True), \
                 patch("builtins.input", return_value="s"), \
                 patch("sys.stdout", stdout_buf):
                with safe_excel_writer(target_path, fallback=True, writer_factory=DirectFileWriter) as writer:
                    writer.write(b"content-in-fallback")

            self.assertEqual(writer.final_path, expected_fallback)
            self.assertTrue(expected_fallback.exists())
            self.assertEqual(expected_fallback.read_bytes(), b"content-in-fallback")
        finally:
            os.chmod(target_path, 0o644)

    def test_fallback_false_raises_permission_error(self):
        """Validates that if fallback=False and the file is locked, PermissionError is raised."""
        target_path = self.test_dir / "no_fallback.xlsx"
        target_path.write_bytes(b"locked")
        os.chmod(target_path, 0o444)

        try:
            with patch("sys.stdin.isatty", return_value=False):
                with self.assertRaises(PermissionError):
                    with safe_excel_writer(target_path, fallback=False, writer_factory=DirectFileWriter) as writer:
                        writer.write(b"will-not-be-saved")

            temp_files = list(self.test_dir.glob(".~tmp_*"))
            self.assertEqual(len(temp_files), 0)
        finally:
            os.chmod(target_path, 0o644)

    def test_exception_inside_with_block_cleans_up(self):
        """
        Validates that an exception raised in user code within the context block
        cleans up temporary files and does not corrupt the target file.
        """
        target_path = self.test_dir / "precious_data.xlsx"
        target_path.write_bytes(b"unmodified-content")

        with self.assertRaises(ZeroDivisionError):
            with safe_excel_writer(target_path, writer_factory=DirectFileWriter) as writer:
                writer.write(b"partial-data")
                _ = 1 / 0

        self.assertEqual(target_path.read_bytes(), b"unmodified-content")
        temp_files = list(self.test_dir.glob(".~tmp_*"))
        self.assertEqual(len(temp_files), 0)

    def test_custom_writer_factory(self):
        """Validates that custom writer factories can be supplied to safe_excel_writer."""
        target_path = self.test_dir / "custom.xlsx"

        def factory(path):
            return DirectFileWriter(path)

        with safe_excel_writer(target_path, writer_factory=factory) as writer:
            writer.write("custom-content")

        self.assertTrue(target_path.exists())
        self.assertEqual(target_path.read_text(encoding="utf-8"), "custom-content")


if __name__ == "__main__":
    unittest.main()
