import contextlib
import importlib.util
import io
import re
import sys
import tempfile
import types
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path
from unittest.mock import Mock, PropertyMock, patch


client_module = types.ModuleType("alm_client")
client_module.HAS_WIN32 = True
client_module.win32com = types.SimpleNamespace(client=types.SimpleNamespace(Dispatch=Mock()))
download_module = types.ModuleType("alm_download")
download_module._load_config = Mock(return_value={})
sso_module = types.ModuleType("alm_sso")
sso_module.build_session = Mock()
sso_module.saml_login = Mock()
sso_module.session_cookie_string = Mock(return_value="cookie")
spec = importlib.util.spec_from_file_location(
    "alm_download_components_test", Path(__file__).resolve().parent.parent / "alm_download_components.py"
)
components = importlib.util.module_from_spec(spec)
with patch.dict(sys.modules, {
    "alm_client": client_module, "alm_download": download_module, "alm_sso": sso_module
}):
    spec.loader.exec_module(components)


def make_component(component_id, name, folder, has_script=True):
    component = Mock()
    component.ID = component_id
    component.Name = name
    component.Folder.Path = folder
    component.HasScript = has_script
    return component


class ComponentDownloadTests(unittest.TestCase):
    def test_command_line_can_disable_repository_export(self):
        with patch.object(sys, "argv", ["alm_download_components.py", "--no-object-repository-export"]):
            args = components.parse_args()
        self.assertTrue(args.no_object_repository_export)

    def test_filters_are_optional_and_combined_and_preview_is_read_only(self):
        chosen = make_component(47, "First", r"Root\Finance")
        others = [
            make_component(48, "First", r"Root\Sales"),
            make_component(49, "Second", r"Root\Finance"),
            make_component(50, "First", r"Root\Finance", has_script=False),
        ]
        connection = Mock()
        connection.ComponentFactory.NewList.return_value = [chosen, *others]
        with tempfile.TemporaryDirectory() as temporary_dir:
            target = Path(temporary_dir) / "output"
            with contextlib.redirect_stdout(io.StringIO()):
                result = components.export_components(
                    connection, target, name_pattern=re.compile("^first$", re.I),
                    folder_pattern=re.compile("finance", re.I), dry_run=True,
                )
            self.assertEqual(result, (1, 1, 0))
            self.assertFalse(target.exists())
            chosen.ExtendedStorage.assert_not_called()

    def test_id_filter_downloads_script_to_absolute_component_directory(self):
        component = make_component(47, "Example", r"Root\Finance")
        storage = component.ExtendedStorage.return_value

        def load_files(filter_value, _):
            root = Path(storage.ClientPath)
            (root / "default.cfg").write_text("test")
            if not filter_value:
                for action in ("Action0", "Action1"):
                    (root / action).mkdir()
                    (root / action / "script.mts").write_text("test")

        storage.Load.side_effect = load_files
        connection = Mock()
        connection.ComponentFactory.Item.return_value = component
        with tempfile.TemporaryDirectory() as temporary_dir:
            with contextlib.redirect_stdout(io.StringIO()):
                result = components.export_components(connection, Path(temporary_dir), component_id=47)
            target = Path(temporary_dir) / "Root" / "Finance" / "47_Example"
            self.assertEqual(result, (1, 1, 0))
            self.assertTrue((target / "Action0" / "script.mts").is_file())
            self.assertTrue((target / "Action1" / "script.mts").is_file())
            self.assertTrue(Path(storage.ClientPath).is_absolute())
            storage.Load.assert_called_once_with("", False)
            connection.ComponentFactory.NewList.assert_not_called()

    def test_existing_component_directory_is_not_overwritten(self):
        component = make_component(47, "Example", "Root")
        connection = Mock()
        connection.ComponentFactory.Item.return_value = component
        with tempfile.TemporaryDirectory() as temporary_dir:
            target = Path(temporary_dir) / "Root" / "47_Example"
            target.mkdir(parents=True)
            existing = target / "script.mts"
            existing.write_text("original")
            with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
                result = components.export_components(connection, Path(temporary_dir), component_id=47)
            self.assertEqual(result, (1, 0, 1))
            self.assertEqual(existing.read_text(), "original")
            component.ExtendedStorage.assert_not_called()

    def test_empty_download_is_reported_as_failure(self):
        component = make_component(47, "Example", "Root")
        connection = Mock()
        connection.ComponentFactory.Item.return_value = component
        with tempfile.TemporaryDirectory() as temporary_dir, \
             contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            result = components.export_components(connection, Path(temporary_dir), component_id=47)
        self.assertEqual(result, (1, 0, 1))

    def test_waits_for_asynchronous_transfer_and_checks_ota_errors(self):
        component = make_component(47, "Example", "Root")
        storage = component.ExtendedStorage.return_value
        connection = Mock()
        connection.ComponentFactory.Item.return_value = component
        with tempfile.TemporaryDirectory() as temporary_dir:
            target = Path(temporary_dir) / "Root" / "47_Example"

            def progress():
                if not target.joinpath("script.mts").exists():
                    target.joinpath("script.mts").write_text("test")
                    return False
                return True

            with patch.object(type(storage), "ActionFinished", new_callable=PropertyMock,
                              side_effect=progress, create=True), \
                 patch.object(components.time, "sleep"), \
                 contextlib.redirect_stdout(io.StringIO()):
                result = components.export_components(connection, Path(temporary_dir), component_id=47)
            self.assertEqual(result, (1, 1, 0))
            storage.GetLastError.assert_called_once_with()

    def test_async_error_is_reported_as_failure(self):
        component = make_component(47, "Example", "Root")
        component.ExtendedStorage.return_value.GetLastError.side_effect = RuntimeError("OTA error")
        connection = Mock()
        connection.ComponentFactory.Item.return_value = component
        with tempfile.TemporaryDirectory() as temporary_dir, \
             contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            result = components.export_components(connection, Path(temporary_dir), component_id=47)
        self.assertEqual(result, (1, 0, 1))

    def test_timeout_cancels_the_transfer(self):
        component = make_component(47, "Example", "Root")
        storage = component.ExtendedStorage.return_value
        storage.ActionFinished = False
        connection = Mock()
        connection.ComponentFactory.Item.return_value = component
        with tempfile.TemporaryDirectory() as temporary_dir, \
             patch.object(components.time, "monotonic", side_effect=[0, 301]), \
             contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            result = components.export_components(connection, Path(temporary_dir), component_id=47)
        self.assertEqual(result, (1, 0, 1))
        storage.Cancel.assert_called_once_with()

    def test_rejects_unsafe_folder_or_component_name(self):
        with tempfile.TemporaryDirectory() as temporary_dir:
            for folder, name in [
                (r"..\outside", "Name"), ("Root", r"..\outside"),
                (r"C:\outside", "Name"), ("NUL.txt", "Name"),
            ]:
                with self.subTest(folder=folder, name=name), self.assertRaises(ValueError):
                    components.component_target(Path(temporary_dir), folder, 47, name)

    def test_connection_is_closed_on_failure(self):
        connection = Mock()
        connection.Connected = True
        connection.ProjectConnected = True
        client_module.win32com.client.Dispatch.return_value = connection
        client = types.SimpleNamespace(session=object(), base="https://example.test/qcbin",
                                       domain="domain", project="project")
        with self.assertRaisesRegex(RuntimeError, "test failure"):
            with components.component_connection(client):
                raise RuntimeError("test failure")
        connection.Disconnect.assert_called_once()
        connection.Logout.assert_called_once()
        connection.ReleaseConnection.assert_called_once()

    def test_download_exports_each_local_repository(self):
        component = make_component(47, "Example", "Root")
        storage = component.ExtendedStorage.return_value
        connection = Mock()
        connection.ComponentFactory.Item.return_value = component

        def download(*_):
            root = Path(storage.ClientPath)
            for action in ("Action0", "Action1"):
                directory = root / action
                directory.mkdir()
                (directory / "ObjectRepository.bdb").write_bytes(b"original")

        def convert(command, **_):
            self.assertEqual(Path(command[-3]).read_bytes(), b"original")
            Path(command[-2]).write_text(
                '<ObjectRepository xmlns="http://www.mercury.com/qtp/ObjectRepository" />'
            )
            Path(command[-1]).write_bytes(b"tsr")
            return types.SimpleNamespace(returncode=0, stdout=b"EXPORT_COMPLETE", stderr=b"")

        storage.Load.side_effect = download
        with tempfile.TemporaryDirectory() as temporary_dir:
            root = Path(temporary_dir)
            cscript = root / "Windows" / "SysWOW64" / "cscript.exe"
            cscript.parent.mkdir(parents=True)
            cscript.touch()
            with patch.dict(components.os.environ, {"SystemRoot": str(root / "Windows")}), \
                 patch.object(components.subprocess, "run", side_effect=convert) as run, \
                 contextlib.redirect_stdout(io.StringIO()):
                result = components.export_components(connection, root / "output", component_id=47)
            self.assertEqual(result, (1, 1, 0))
            self.assertEqual(run.call_count, 2)
            for action in ("Action0", "Action1"):
                directory = root / "output" / "Root" / "47_Example" / action
                self.assertEqual((directory / "ObjectRepository.bdb").read_bytes(), b"original")
                self.assertTrue((directory / "ObjectRepository.xml").is_file())
                self.assertEqual((directory / "ObjectRepository.tsr").read_bytes(), b"tsr")

    def test_repository_export_can_be_disabled(self):
        component = make_component(47, "Example", "Root")
        storage = component.ExtendedStorage.return_value
        connection = Mock()
        connection.ComponentFactory.Item.return_value = component
        storage.Load.side_effect = lambda *_: (Path(storage.ClientPath) / "ObjectRepository.bdb").touch()
        with tempfile.TemporaryDirectory() as temporary_dir, \
             patch.object(components, "export_object_repositories") as export, \
             contextlib.redirect_stdout(io.StringIO()):
            result = components.export_components(
                connection, Path(temporary_dir), component_id=47, export_repositories=False,
            )
        self.assertEqual(result, (1, 1, 0))
        export.assert_not_called()

    def test_repository_export_failure_is_reported_as_component_failure(self):
        component = make_component(47, "Example", "Root")
        storage = component.ExtendedStorage.return_value
        connection = Mock()
        connection.ComponentFactory.Item.return_value = component
        storage.Load.side_effect = lambda *_: (Path(storage.ClientPath) / "ObjectRepository.bdb").touch()
        errors = io.StringIO()
        with tempfile.TemporaryDirectory() as temporary_dir, \
             patch.object(components, "export_object_repositories", side_effect=RuntimeError("COM error")), \
             contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(errors):
            result = components.export_components(connection, Path(temporary_dir), component_id=47)
        self.assertEqual(result, (1, 0, 1))
        self.assertIn("COM error", errors.getvalue())

    def test_repository_output_collision_does_not_overwrite(self):
        with tempfile.TemporaryDirectory() as temporary_dir:
            root = Path(temporary_dir)
            cscript = root / "Windows" / "SysWOW64" / "cscript.exe"
            cscript.parent.mkdir(parents=True)
            cscript.touch()
            (root / "ObjectRepository.bdb").touch()
            xml = root / "ObjectRepository.xml"
            xml.write_text("existing")
            with patch.dict(components.os.environ, {"SystemRoot": str(root / "Windows")}), \
                 patch.object(components.subprocess, "run") as run:
                with self.assertRaises(FileExistsError):
                    components.export_object_repositories(root)
            self.assertEqual(xml.read_text(), "existing")
            run.assert_not_called()

    def test_no_repository_does_not_require_uft(self):
        with tempfile.TemporaryDirectory() as temporary_dir, \
             patch.dict(components.os.environ, {}, clear=True), \
             patch.object(components.subprocess, "run") as run:
            self.assertEqual(components.export_object_repositories(Path(temporary_dir)), 0)
        run.assert_not_called()

    def test_failed_or_invalid_conversion_does_not_publish_files(self):
        with tempfile.TemporaryDirectory() as temporary_dir:
            root = Path(temporary_dir)
            cscript = root / "Windows" / "SysWOW64" / "cscript.exe"
            cscript.parent.mkdir(parents=True)
            cscript.touch()
            (root / "ObjectRepository.bdb").write_bytes(b"original")
            failure = types.SimpleNamespace(returncode=1, stdout=b"", stderr="COM error".encode("utf-16-le"))

            def invalid_xml(command, **_):
                Path(command[-2]).write_text("not XML")
                Path(command[-1]).write_bytes(b"tsr")
                return types.SimpleNamespace(returncode=0, stdout=b"EXPORT_COMPLETE", stderr=b"")

            with patch.dict(components.os.environ, {"SystemRoot": str(root / "Windows")}), \
                 contextlib.redirect_stdout(io.StringIO()):
                with patch.object(components.subprocess, "run", return_value=failure), \
                     self.assertRaisesRegex(RuntimeError, "COM error"):
                    components.export_object_repositories(root)
                with patch.object(components.subprocess, "run", return_value=types.SimpleNamespace(
                        returncode=0, stdout=b"", stderr=b"Native error")), \
                     self.assertRaisesRegex(RuntimeError, "Native error"):
                    components.export_object_repositories(root)
                with patch.object(components.subprocess, "run", side_effect=invalid_xml), \
                     self.assertRaises(ET.ParseError):
                    components.export_object_repositories(root)
            self.assertFalse((root / "ObjectRepository.xml").exists())
            self.assertFalse((root / "ObjectRepository.tsr").exists())


if __name__ == "__main__":
    unittest.main()
