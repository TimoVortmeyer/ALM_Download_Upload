import contextlib
import importlib
import io
import sys
import types
import unittest
from argparse import Namespace
from unittest.mock import Mock, patch


client_module = types.ModuleType("alm_client")
client_module.ALMClient = Mock()
sso_module = types.ModuleType("alm_sso")
sso_module.build_session = Mock()
sso_module.saml_login = Mock()
with patch.dict(sys.modules, {"alm_client": client_module, "alm_sso": sso_module}):
    alm_download = importlib.import_module("alm_download")


class DownloadSelectionTests(unittest.TestCase):
    def run_download(self, exclude_file_regex=None, regex=".*", regex_filename=None, resources=None):
        if resources is None:
            resources = [
                {"id": "1", "name": "Tabelle", "storage_path": "Tabelle.XLSX", "local_folder": ""},
                {"id": "2", "name": "Bibliothek", "storage_path": r"Ordner.xlsx\Bibliothek.qfl", "local_folder": ""},
                {"id": "3", "name": "Unbekannt", "storage_path": "", "local_folder": ""},
                {"id": "4", "name": "Andere", "storage_path": "andere.xlsx", "local_folder": ""},
            ]
        args = Namespace(
            server="https://example.test", domain="domain", project="project",
            user="user", password="password", regex=regex, output_dir="unused",
            alm_folder="", use_resource_name=False, verbose=False, dry_run=True,
            sso_debug=False, exclude_file_regex=exclude_file_regex, regex_filename=regex_filename,
        )
        client = Mock()
        client.list_resources.return_value = resources
        output = io.StringIO()
        with patch.object(alm_download, "parse_args", return_value=args), \
             patch.object(alm_download, "ALMClient", return_value=client), \
             patch.object(alm_download, "build_session"), \
             patch.object(alm_download, "saml_login"), \
             contextlib.redirect_stdout(output):
            alm_download.main()
        return client, output.getvalue()

    def test_excludes_xlsx_and_warns_when_storage_path_is_missing(self):
        client, output = self.run_download(exclude_file_regex=r"\.xlsx$")
        downloaded = [call.args[0]["name"] for call in client.download_resource.call_args_list]
        self.assertEqual(downloaded, ["Bibliothek"])
        self.assertIn("Unbekannt", output)
        self.assertIn("Dateiname im ALM-Speicherpfad fehlt", output)

    def test_without_exclusion_all_resources_remain_selected(self):
        client, _ = self.run_download(exclude_file_regex=None)
        downloaded = [call.args[0]["name"] for call in client.download_resource.call_args_list]
        self.assertEqual(downloaded, ["Tabelle", "Bibliothek", "Unbekannt", "Andere"])

    def test_command_line_accepts_exclusion(self):
        with patch.object(sys, "argv", ["alm_download.py", "--exclude-file-regex", r"\.xlsx$"]):
            self.assertEqual(alm_download.parse_args().exclude_file_regex, r"\.xlsx$")

    def test_regex_can_exclude_different_file_types(self):
        client, _ = self.run_download(exclude_file_regex=r"\.(qfl|xlsx)$")
        self.assertEqual(client.download_resource.call_count, 0)

    def test_invalid_exclusion_regex_is_reported(self):
        output = io.StringIO()
        with contextlib.redirect_stderr(output), self.assertRaises(SystemExit) as exc:
            self.run_download(exclude_file_regex="[")
        self.assertEqual(exc.exception.code, 1)
        self.assertIn("Ungültiger Ausschluss-Regex", output.getvalue())

    def test_filename_negative_lookahead_and_missing_filename(self):
        client, output = self.run_download(regex_filename=r"^(?!.*\.xlsx$).*")
        downloaded = [call.args[0]["name"] for call in client.download_resource.call_args_list]
        self.assertEqual(downloaded, ["Bibliothek"])
        self.assertIn("Unbekannt", output)

    def test_documented_filename_filter_excludes_requested_extensions(self):
        paths = ["one.xls", "two.XLSX", "three.pdf", "four.CSV", "library.qfl", "RESOURCE_DIR"]
        resources = [
            {"id": str(i), "name": path, "storage_path": path, "local_folder": ""}
            for i, path in enumerate(paths)
        ]
        client, _ = self.run_download(
            regex_filename=r"^(?!.*\.(xls|xlsx|pdf|csv)$).*", resources=resources
        )
        selected = [call.args[0]["name"] for call in client.download_resource.call_args_list]
        self.assertEqual(selected, ["library.qfl", "RESOURCE_DIR"])

    def test_name_and_filename_filters_are_combined(self):
        client, _ = self.run_download(regex="bibliothek", regex_filename=r"\.QFL$")
        self.assertEqual(client.download_resource.call_args.args[0]["name"], "Bibliothek")
        self.assertEqual(client.download_resource.call_count, 1)
        client, _ = self.run_download(regex="tabelle", regex_filename=r"\.qfl$")
        self.assertEqual(client.download_resource.call_count, 0)

    def test_regex_options_and_short_alias(self):
        for option in ("-r", "--regex-Ressourcename", "--regex-ressourcename"):
            with self.subTest(option=option), patch.object(
                sys, "argv", ["alm_download.py", option, "resource", "--regex-Filename", "file"]
            ):
                args = alm_download.parse_args()
                self.assertEqual(args.regex, "resource")
                self.assertEqual(args.regex_filename, "file")
        with patch.object(sys, "argv", ["alm_download.py", "--regex-filename", "file"]):
            self.assertEqual(alm_download.parse_args().regex_filename, "file")

    def test_removed_regex_option_is_not_accepted(self):
        for option in ("--regex", "--regex=resource"):
            with self.subTest(option=option), \
                 patch.object(sys, "argv", ["alm_download.py", option]), \
                 contextlib.redirect_stderr(io.StringIO()), \
                 self.assertRaises(SystemExit) as exc:
                alm_download.parse_args()
            self.assertEqual(exc.exception.code, 2)

    def test_invalid_filename_regex_is_reported(self):
        output = io.StringIO()
        with contextlib.redirect_stderr(output), self.assertRaises(SystemExit) as exc:
            self.run_download(regex_filename="[")
        self.assertEqual(exc.exception.code, 1)
        self.assertIn("Ungültiger Dateiname-Regex", output.getvalue())


if __name__ == "__main__":
    unittest.main()
