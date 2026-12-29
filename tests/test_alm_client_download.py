import contextlib
import importlib.util
import io
import os
import sys
import tempfile
import types
import unittest
from pathlib import Path
from unittest.mock import Mock, patch


requests_module = types.ModuleType("requests")
requests_module.Session = object
requests_module.Response = object
sso_module = types.ModuleType("alm_sso")
sso_module.session_cookie_string = Mock(return_value="cookie")
spec = importlib.util.spec_from_file_location(
    "alm_client_test_module", Path(__file__).resolve().parent.parent / "alm_client.py"
)
alm_client = importlib.util.module_from_spec(spec)
with patch.dict(sys.modules, {"requests": requests_module, "alm_sso": sso_module}), \
     patch.object(sys, "platform", "test"):
    spec.loader.exec_module(alm_client)


class ClientDownloadTests(unittest.TestCase):
    def test_relative_output_dir_is_passed_to_ota_as_absolute(self):
        client = alm_client.ALMClient.__new__(alm_client.ALMClient)
        client._ota_download = Mock()
        resource = {
            "id": "1", "name": "Resource", "storage_path": "data.qfl",
            "local_folder": "Folder",
        }
        with tempfile.TemporaryDirectory(dir=".") as temporary_dir:
            relative_dir = Path(os.path.relpath(temporary_dir))
            with contextlib.redirect_stdout(io.StringIO()):
                client.download_resource(resource, relative_dir)
            _, local_dir, local_file = client._ota_download.call_args.args
            self.assertTrue(local_dir.is_absolute())
            self.assertTrue(local_file.is_absolute())
            self.assertEqual(local_dir, (relative_dir / "Resources" / "Folder").resolve())
            self.assertEqual(local_file, local_dir / "data.qfl")

    def test_directory_resource_is_reported_as_directory(self):
        client = alm_client.ALMClient.__new__(alm_client.ALMClient)
        client.session = Mock()
        client.base = "https://example.test/qcbin"
        client.domain = "domain"
        client.project = "project"
        connection = Mock()
        connection.Connected = True
        connection.ProjectConnected = True
        resource = connection.QCResourceFactory.Item.return_value
        resource.FileName = "RESOURCE_DIR"
        win32com = types.SimpleNamespace(client=types.SimpleNamespace(Dispatch=Mock(return_value=connection)))
        with tempfile.TemporaryDirectory() as temporary_dir:
            local_dir = Path(temporary_dir)
            local_file = local_dir / "RESOURCE_DIR"
            local_file.mkdir()
            output = io.StringIO()
            with patch.object(alm_client, "HAS_WIN32", True), \
                 patch.object(alm_client, "win32com", win32com, create=True), \
                 contextlib.redirect_stdout(output):
                client._ota_download("1", local_dir, local_file)
            self.assertIn("(Verzeichnis)", output.getvalue())


if __name__ == "__main__":
    unittest.main()
