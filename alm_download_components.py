#!/usr/bin/env python3
"""Exportiert automatisierte ALM Business Components in lokale Verzeichnisse."""

import argparse
import locale
import ntpath
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import xml.etree.ElementTree as ET
from contextlib import contextmanager
from pathlib import Path, PureWindowsPath

import alm_client
from alm_download import _load_config
from alm_sso import build_session, saml_login, session_cookie_string


def parse_args() -> argparse.Namespace:
    cfg = _load_config()
    parser = argparse.ArgumentParser(
        description="Exportiert Skripte automatisierter ALM Business Components.",
        allow_abbrev=False,
    )
    parser.add_argument("-s", "--server", default=cfg.get("server", ""))
    parser.add_argument("-d", "--domain", default=cfg.get("domain", ""))
    parser.add_argument("-p", "--project", default=cfg.get("project", ""))
    parser.add_argument("-u", "--user", default=cfg.get("user", ""))
    parser.add_argument("-w", "--password", default=cfg.get("password", ""))
    parser.add_argument("-o", "--output-dir", default=cfg.get("component_output_dir", "./alm_components"))
    parser.add_argument("--component-id", type=int, help="Exakte Komponenten-ID")
    parser.add_argument("--regex-name", help="Regex für den Komponentennamen")
    parser.add_argument("--regex-folder", help="Regex für den vollständigen ALM-Ordnerpfad")
    parser.add_argument(
        "--no-object-repository-export", action="store_true",
        help="Experimentellen Export lokaler Object Repositories nach XML und TSR deaktivieren",
    )
    parser.add_argument("--dry-run", action="store_true", help="Nur passende Komponenten anzeigen")
    parser.add_argument("-v", "--verbose", action="store_true")
    parser.add_argument("--sso-debug", action="store_true")
    return parser.parse_args()


@contextmanager
def component_connection(client):
    if not alm_client.HAS_WIN32:
        raise RuntimeError("Die ALM-OTA-Schnittstelle und pywin32 sind auf Windows erforderlich.")
    cookies = session_cookie_string(client.session)
    if not cookies:
        raise RuntimeError("Keine Session-Cookies vorhanden.")

    connection = alm_client.win32com.client.Dispatch("TDApiOle80.TDConnection")
    try:
        connection.InitConnectionWithCookies(client.base + "/", cookies)
        if not connection.Connected:
            raise RuntimeError("OTA-Verbindung zum Server fehlgeschlagen.")
        connection.Connect(client.domain, client.project)
        if not connection.ProjectConnected:
            raise RuntimeError(f"OTA-Verbindung zum Projekt '{client.project}' fehlgeschlagen.")
        yield connection
    finally:
        if connection.ProjectConnected:
            connection.Disconnect()
        if connection.Connected:
            connection.Logout()
        connection.ReleaseConnection()


def component_target(output_dir: Path, folder: str, component_id: int, name: str) -> Path:
    folder_path = PureWindowsPath(folder)
    if folder_path.is_absolute() or folder_path.drive:
        raise ValueError(f"Ungültiger ALM-Ordnerpfad: {folder!r}")

    parts = folder_path.parts + (f"{component_id}_{name}",)
    for part in parts:
        reserved = ntpath.isreserved(part) if hasattr(ntpath, "isreserved") else PureWindowsPath(part).is_reserved()
        if (
            not part or part in (".", "..") or part.endswith((" ", "."))
            or re.search(r'[<>:"/\\|?*\x00-\x1f]', part)
            or reserved
        ):
            raise ValueError(f"Ungültiger lokaler Pfadbestandteil: {part!r}")
    root = output_dir.resolve()
    target = root.joinpath(*parts)
    try:
        target.resolve().relative_to(root)
    except ValueError as exc:
        raise ValueError(f"Zielpfad liegt außerhalb des Ausgabeverzeichnisses: {target}") from exc
    return target


def export_object_repositories(target: Path) -> int:
    repositories = sorted(
        path for path in target.rglob("*")
        if path.is_file() and path.name.casefold() == "objectrepository.bdb"
    )
    if not repositories:
        return 0

    system_root = os.environ.get("SystemRoot")
    if not system_root:
        raise RuntimeError("SystemRoot ist nicht gesetzt; der Windows Script Host ist erforderlich.")
    windows = Path(system_root)
    cscript = windows / "SysWOW64" / "cscript.exe"
    if not cscript.is_file():
        cscript = windows / "System32" / "cscript.exe"
    if not cscript.is_file():
        raise RuntimeError("Der Windows Script Host (cscript.exe) wurde nicht gefunden.")
    helper = Path(__file__).with_name("export_object_repository.vbs")

    print("\n    Hinweis: Der direkte BDB-Export ist von OpenText nicht dokumentiert.")
    for repository in repositories:
        destinations = (repository.with_suffix(".xml"), repository.with_suffix(".tsr"))
        for destination in destinations:
            if destination.exists():
                raise FileExistsError(f"Object-Repository-Zieldatei existiert bereits: {destination}")

        with tempfile.TemporaryDirectory(prefix="alm-object-repository-") as directory:
            workdir = Path(directory)
            source = workdir / "ObjectRepository.bdb"
            xml = workdir / "ObjectRepository.xml"
            tsr = workdir / "ObjectRepository.tsr"
            shutil.copyfile(repository, source)
            try:
                result = subprocess.run(
                    [str(cscript), "//Nologo", str(helper), str(source), str(xml), str(tsr)],
                    capture_output=True, timeout=300, check=False,
                )
            except subprocess.TimeoutExpired as exc:
                raise RuntimeError(f"Object-Repository-Export nach 300 Sekunden abgebrochen: {repository}") from exc
            stdout = result.stdout.decode(locale.getpreferredencoding(False), errors="replace").strip()
            if result.returncode or "EXPORT_COMPLETE" not in stdout:
                error = result.stderr
                encoding = "utf-16-le" if b"\x00" in error else locale.getpreferredencoding(False)
                detail = error.decode(encoding, errors="replace").strip() or stdout
                raise RuntimeError(
                    f"Object-Repository-Export fehlgeschlagen: {repository} "
                    f"(Exitcode {result.returncode}): {detail or 'keine Fehlermeldung'}"
                )
            root = ET.parse(xml).getroot()
            if root.tag != "{http://www.mercury.com/qtp/ObjectRepository}ObjectRepository":
                raise RuntimeError(f"Unerwartetes XML-Format für Object Repository: {repository}")
            if not tsr.is_file() or tsr.stat().st_size == 0:
                raise RuntimeError(f"Keine gültige TSR-Datei erzeugt: {repository}")
            for source_file, destination in zip((xml, tsr), destinations):
                with source_file.open("rb") as source_stream, destination.open("xb") as target_stream:
                    shutil.copyfileobj(source_stream, target_stream)
        print(f"    Object Repository exportiert: {repository}")
    return len(repositories)


def export_components(connection, output_dir: Path, component_id=None,
                      name_pattern=None, folder_pattern=None, dry_run=False,
                      export_repositories=True) -> tuple:
    factory = connection.ComponentFactory
    if component_id is not None:
        component = factory.Item(component_id)
        if component is None:
            raise RuntimeError(f"Komponente mit ID {component_id} nicht gefunden.")
        components = [component]
    else:
        components = factory.NewList("")

    selected = succeeded = failed = 0
    for component in components:
        label = "unbekannte Komponente"
        try:
            current_id = int(component.ID)
            name = component.Name
            label = f"{current_id} {name}"
            folder = component.Folder.Path
            if name_pattern is not None and not name_pattern.search(name):
                continue
            if folder_pattern is not None and not folder_pattern.search(folder):
                continue
            if not component.HasScript:
                print(f"  Übersprungen: {current_id} {name} (kein Skript vorhanden)")
                continue

            target = component_target(output_dir, folder, current_id, name)
            selected += 1
            print(f"  -> [{current_id}] {folder}\\{name} -> {target}", end="", flush=True)
            if dry_run:
                print("  [DRY-RUN]")
                succeeded += 1
                continue

            target.parent.mkdir(parents=True, exist_ok=True)
            target.mkdir(exist_ok=False)
            storage = component.ExtendedStorage(0)
            storage.ClientPath = str(target)
            # Ein leerer OTA-Filter lädt auch die Unterverzeichnisse.
            storage.Load("", False)
            deadline = time.monotonic() + 300
            while not storage.ActionFinished:
                if time.monotonic() >= deadline:
                    storage.Cancel()
                    raise TimeoutError("OTA-Skripttransfer nach 300 Sekunden nicht abgeschlossen.")
                time.sleep(0.1)
            storage.GetLastError()
            if not any(path.is_file() for path in target.rglob("*")):
                raise RuntimeError(f"Keine Skriptdateien im Zielverzeichnis {target} gefunden.")
            if export_repositories:
                export_object_repositories(target)
            print("  [OK]")
            succeeded += 1
        except Exception as exc:
            print(f"\n  Fehler beim Export von {label}: {exc}", file=sys.stderr)
            failed += 1

    return selected, succeeded, failed


def main() -> None:
    import getpass

    args = parse_args()
    if args.component_id is not None and args.component_id <= 0:
        print("Die Komponenten-ID muss positiv sein.", file=sys.stderr)
        sys.exit(1)
    try:
        name_pattern = re.compile(args.regex_name, re.IGNORECASE) if args.regex_name is not None else None
        folder_pattern = re.compile(args.regex_folder, re.IGNORECASE) if args.regex_folder is not None else None
    except re.error as exc:
        print(f"Ungültiger Regex: {exc}", file=sys.stderr)
        sys.exit(1)

    server = args.server or input("ALM-Server-URL : ").strip()
    domain = args.domain or input("Domain         : ").strip()
    project = args.project or input("Projekt        : ").strip()
    user = args.user or input("Benutzername   : ").strip()
    password = args.password or getpass.getpass("Passwort       : ")
    client = alm_client.ALMClient(build_session(), server, domain, project, verbose=args.verbose)

    try:
        print("[1/3] SSO-Login ...")
        saml_login(client.session, client.base, user, password, debug=args.sso_debug)
        print("[2/3] ALM-Session aktivieren ...")
        client.activate_alm_session()
        print("[3/3] Business Components auswählen und exportieren ...")
        with component_connection(client) as connection:
            selected, succeeded, failed = export_components(
                connection, Path(args.output_dir), args.component_id,
                name_pattern, folder_pattern, args.dry_run,
                not args.no_object_repository_export,
            )
        print(f"\n  Ergebnis: {selected} ausgewählt | {succeeded} erfolgreich | {failed} Fehler")
        if failed:
            sys.exit(1)
    except Exception as exc:
        print(f"\n  Fehler: {exc}", file=sys.stderr)
        sys.exit(1)
    except KeyboardInterrupt:
        print("\nAbgebrochen.", file=sys.stderr)
        sys.exit(130)


if __name__ == "__main__":
    main()
