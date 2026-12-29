import contextlib
import io
import sys
import unittest
from unittest.mock import Mock, call, patch

import alm_credentials


@unittest.skipUnless(sys.platform == "win32", "Windows-Anmeldeinformationsverwaltung erforderlich")
class SessionPasswordTests(unittest.TestCase):
    def setUp(self):
        self.store = {}
        self.login = Mock()
        read = patch.object(alm_credentials, "_read_password", side_effect=self.store.get)
        write = patch.object(
            alm_credentials, "_write_password",
            side_effect=lambda target, user, password: self.store.update({target: password}),
        )
        delete = patch.object(alm_credentials, "_delete_password", side_effect=self.store.pop)
        prompt = patch.object(alm_credentials.getpass, "getpass", return_value="secret")
        for item in (read, write, delete, prompt):
            self.addCleanup(item.stop)
        self.read = read.start()
        self.write = write.start()
        self.delete = delete.start()
        self.prompt = prompt.start()

    def authenticate(self, server="https://example.test/qcbin", user="alice", password=""):
        alm_credentials.login_with_password("session", server, user, password, self.login)

    def test_password_is_reused_only_for_same_server_and_user(self):
        self.authenticate()
        self.authenticate()
        self.prompt.assert_called_once()
        self.assertEqual(self.login.call_count, 2)
        self.assertEqual(self.login.call_args.args[3], "secret")
        self.authenticate(user="bob")
        self.authenticate(server="https://other.test/qcbin")
        self.assertEqual(self.prompt.call_count, 3)

    def test_explicit_password_takes_precedence_without_changing_cache(self):
        self.authenticate()
        self.authenticate(password="explicit")
        self.authenticate()
        self.assertEqual([entry.args[3] for entry in self.login.call_args_list],
                         ["secret", "explicit", "secret"])
        self.assertEqual(self.prompt.call_count, 1)

    def test_rejected_cached_password_is_replaced_after_successful_login(self):
        self.authenticate()
        self.login.reset_mock()
        self.login.side_effect = [alm_credentials.SSOAuthenticationError("rejected"), None]
        self.prompt.return_value = "new secret"
        with contextlib.redirect_stdout(io.StringIO()):
            self.authenticate()
        self.assertEqual([entry.args[3] for entry in self.login.call_args_list],
                         ["secret", "new secret"])
        self.delete.assert_called_once()
        self.assertEqual(list(self.store.values()), ["new secret"])

    def test_failed_new_password_is_not_cached(self):
        self.login.side_effect = alm_credentials.SSOAuthenticationError("rejected")
        with self.assertRaises(alm_credentials.SSOAuthenticationError):
            self.authenticate()
        self.write.assert_not_called()

    def test_unrelated_login_failure_does_not_remove_cached_password(self):
        self.authenticate()
        self.login.side_effect = RuntimeError("network error")
        with self.assertRaisesRegex(RuntimeError, "network error"):
            self.authenticate()
        self.delete.assert_not_called()
        self.assertEqual(list(self.store.values()), ["secret"])

    def test_read_failure_warns_and_authenticates(self):
        self.read.side_effect = RuntimeError("not session-bound")
        output = io.StringIO()
        with contextlib.redirect_stderr(output):
            self.authenticate()
        self.assertIn("nicht gelesen", output.getvalue())
        self.assertEqual(self.login.call_args, call(
            "session", "https://example.test/qcbin", "alice", "secret", debug=False
        ))


@unittest.skipUnless(sys.platform == "win32", "Windows-Anmeldeinformationsverwaltung erforderlich")
class WindowsCredentialFormatTests(unittest.TestCase):
    def test_write_passes_unicode_to_pywin32_and_limits_persistence_to_session(self):
        with patch.object(alm_credentials.win32cred, "CredWrite") as write:
            alm_credentials._write_password("target", "user", "Grüße")
        credential = write.call_args.args[0]
        self.assertEqual(credential["CredentialBlob"], "Grüße")
        self.assertEqual(credential["Persist"], alm_credentials.win32cred.CRED_PERSIST_SESSION)

    def test_read_decodes_pywin32_utf16_bytes(self):
        record = {
            "Persist": alm_credentials.win32cred.CRED_PERSIST_SESSION,
            "CredentialBlob": "Grüße".encode("utf-16-le"),
        }
        with patch.object(alm_credentials.win32cred, "CredRead", return_value=record):
            self.assertEqual(alm_credentials._read_password("target"), "Grüße")


if __name__ == "__main__":
    unittest.main()
