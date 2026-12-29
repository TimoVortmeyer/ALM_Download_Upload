"""Sitzungsgebundener Passwortspeicher für die ALM-Anmeldung."""

import getpass
import hashlib
import json
import sys

if sys.platform == "win32":
    import pywintypes
    import win32cred
    import winerror


class SSOAuthenticationError(RuntimeError):
    """Der SSO-Anbieter hat die Zugangsdaten zurückgewiesen."""


def _target(server: str, user: str) -> str:
    identity = json.dumps([server.rstrip("/"), user], ensure_ascii=False)
    return "ALM_Download_Upload:" + hashlib.sha256(identity.encode("utf-8")).hexdigest()


def _read_password(target: str):
    try:
        credential = win32cred.CredRead(target, win32cred.CRED_TYPE_GENERIC)
    except pywintypes.error as exc:
        if exc.winerror == winerror.ERROR_NOT_FOUND:
            return None
        raise
    if credential["Persist"] != win32cred.CRED_PERSIST_SESSION:
        raise RuntimeError("Der gespeicherte Eintrag ist nicht sitzungsgebunden.")
    return credential["CredentialBlob"].decode("utf-16-le")


def _write_password(target: str, user: str, password: str) -> None:
    win32cred.CredWrite({
        "Type": win32cred.CRED_TYPE_GENERIC,
        "TargetName": target,
        "UserName": user,
        "CredentialBlob": password,
        "Persist": win32cred.CRED_PERSIST_SESSION,
    }, 0)


def _delete_password(target: str) -> None:
    try:
        win32cred.CredDelete(target, win32cred.CRED_TYPE_GENERIC, 0)
    except pywintypes.error as exc:
        if exc.winerror != winerror.ERROR_NOT_FOUND:
            raise


def login_with_password(session, server: str, user: str, password: str, login,
                        debug: bool = False) -> None:
    """Verwendet explizite oder sitzungsgebundene Zugangsdaten für den SSO-Login."""
    if password:
        login(session, server, user, password, debug=debug)
        return

    if sys.platform != "win32":
        login(session, server, user, getpass.getpass("Passwort       : "), debug=debug)
        return

    target = _target(server, user)
    try:
        cached_password = _read_password(target)
    except (pywintypes.error, RuntimeError, UnicodeDecodeError) as exc:
        print(f"  Warnung: Sitzungspasswort konnte nicht gelesen werden: {exc}", file=sys.stderr)
        cached_password = None

    if cached_password is not None:
        try:
            login(session, server, user, cached_password, debug=debug)
            return
        except SSOAuthenticationError:
            try:
                _delete_password(target)
            except pywintypes.error as exc:
                print(f"  Warnung: Sitzungspasswort konnte nicht gelöscht werden: {exc}", file=sys.stderr)
            print("  Gespeichertes Passwort abgelehnt; bitte erneut eingeben.")

    password = getpass.getpass("Passwort       : ")
    login(session, server, user, password, debug=debug)
    try:
        _write_password(target, user, password)
    except pywintypes.error as exc:
        print(f"  Warnung: Sitzungspasswort konnte nicht gespeichert werden: {exc}", file=sys.stderr)
