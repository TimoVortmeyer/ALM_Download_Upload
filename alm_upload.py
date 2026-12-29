#!/usr/bin/env python3
"""
alm_upload.py – CLI zum Upload einer lokalen Ordnerstruktur als ALM Test-Resources
====================================================================================
    python alm_upload.py [Optionen]

    -s  --server            ALM-Server-URL        z.B. https://alm.example.com/qcbin
    -d  --domain            ALM-Domain
    -p  --project           ALM-Projekt
    -u  --user              Benutzername
    -w  --password          Passwort
    -i  --input-dir         Wurzelverzeichnis des lokalen Uploads (muss 'Resources' heißen)
    -v  --verbose           Ausführliche Ausgabe
        --dry-run           Nur auflisten, kein Upload
        --sso-debug         SSO-Schrittdiagnose (nur bei Auth-Problemen)

Aufbau der lokalen Ordnerstruktur:
    Resources/                     <- Pflicht-Wurzel
        Ordner_A/
            Testdaten.xlsx         <- wird als Resource "Testdaten" mit Anhang "Testdaten.xlsx" angelegt
        Ordner_B/
            Unterordner/
                Export.xlsx

Ablauf:
    1. Alle lokalen Verzeichnisse unterhalb von Resources werden im ALM als Resource-Ordner angelegt
       (bereits vorhandene Ordner werden wiederverwendet).
    2. Jede Datei wird als Test Resource angelegt (neu) oder als neue Version aktualisiert (vorhanden).
    3. Am Ende wird jede Resource eingecheckt mit Kommentar "Auto-Import <TT.MM.JJJJ HH:MM:SS>".
"""

# Standard-Bibliotheken
import argparse
import configparser
import getpass
import sys
from datetime import datetime
from pathlib import Path

# Lokale Anwendungs-Module
from alm_client import ALMClient
from alm_sso import build_session, saml_login

# Globale Konstante
CONFIG_FILE = Path(__file__).parent / "alm_upload_config.ini"
RESOURCES_ROOT = "Resources"


def _load_config() -> configparser.SectionProxy:
    """Lädt die Konfiguration aus der alm_upload_config.ini Datei."""
    cfg = configparser.ConfigParser()
    if CONFIG_FILE.exists():
        cfg.read(CONFIG_FILE, encoding="utf-8")
    if "alm" not in cfg:
        cfg["alm"] = {}
    return cfg["alm"]


def parse_args() -> argparse.Namespace:
    """Parst Kommandozeilen-Argumente und berücksichtigt Defaults aus der Config."""
    cfg = _load_config()
    p = argparse.ArgumentParser(
        description="Lädt eine lokale Ordnerstruktur als Test-Ressourcen in OpenText ALM hoch.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    p.add_argument("-s", "--server",      default=cfg.get("server", ""))
    p.add_argument("-d", "--domain",      default=cfg.get("domain", ""))
    p.add_argument("-p", "--project",     default=cfg.get("project", ""))
    p.add_argument("-u", "--user",        default=cfg.get("user", ""))
    p.add_argument("-w", "--password",    default=cfg.get("password", ""))
    p.add_argument("-i", "--input-dir",   default=cfg.get("input_dir", ""))
    p.add_argument("-v", "--verbose",     action="store_true")
    p.add_argument("--dry-run",           action="store_true")
    p.add_argument("--sso-debug",         action="store_true")
    return p.parse_args()


def main() -> None:
    """Hauptfunktion zur Steuerung des Upload-Prozesses."""
    args = parse_args()

    server    = args.server    or input("ALM-Server-URL : ").strip()
    domain    = args.domain    or input("Domain         : ").strip()
    project   = args.project   or input("Projekt        : ").strip()
    user      = args.user      or input("Benutzername   : ").strip()
    password  = args.password  or getpass.getpass("Passwort       : ")
    input_dir = args.input_dir or input("Upload-Ordner  : ").strip()

    # Eingabepfad normalisieren und Pflicht-Prüfung auf 'Resources'-Wurzel
    root_path = Path(input_dir).resolve()
    if not root_path.exists():
        print(f"Fehler: Verzeichnis '{root_path}' nicht gefunden.", file=sys.stderr)
        sys.exit(1)
    if root_path.name != RESOURCES_ROOT:
        print(
            f"Fehler: Das Wurzelverzeichnis muss '{RESOURCES_ROOT}' heißen, "
            f"gefunden: '{root_path.name}'.",
            file=sys.stderr,
        )
        sys.exit(1)

    # Alle Dateien unterhalb des Wurzelverzeichnisses einlesen
    all_files = sorted(root_path.rglob("*"))
    upload_files = [f for f in all_files if f.is_file()]

    if not upload_files:
        print("Keine Dateien im Quellverzeichnis gefunden – Skript wird beendet.")
        return

    # Basis-URL bereinigen
    raw_server = server.rstrip("/")
    if raw_server.lower().endswith("/qcbin"):
        raw_server = raw_server[:-len("/qcbin")]
    alm_base = f"{raw_server}/qcbin"

    timestamp = datetime.now().strftime("%d.%m.%Y %H:%M:%S")

    # --- Ausgabe-Header ---
    print("\n" + "=" * 62)
    print("  OpenText ALM - Test Resource Uploader (SAML2 SSO)")
    print("=" * 62)
    print(f"  ALM-Server  : {alm_base}")
    print(f"  Domain      : {domain}")
    print(f"  Projekt     : {project}")
    print(f"  Benutzer    : {user}")
    print(f"  Quellordner : {root_path}")
    print(f"  Dateien     : {len(upload_files)}")
    print(f"  Timestamp   : {timestamp}")
    if args.dry_run:
        print("  Modus       : DRY-RUN (kein Upload)")
    print("=" * 62 + "\n")

    if args.dry_run:
        print("[DRY-RUN] Folgende Dateien würden hochgeladen:")
        for f in upload_files:
            rel = f.relative_to(root_path.parent)
            print(f"  {rel}")
        print()
        return

    session = build_session()

    try:
        print("[1/4] SSO-Login (NetIQ OSP / SAML2) ...")
        saml_login(session, alm_base, user, password, debug=args.sso_debug)
        print()

        print("[2/4] ALM-Session aktivieren ...")
        client = ALMClient(session, server, domain, project, verbose=args.verbose)
        client.activate_alm_session()
        print()

        print("[3/4] Ordnerstruktur im ALM sicherstellen ...")
        client.ensure_folder_structure(root_path)
        print()

        print("[4/4] Dateien hochladen / aktualisieren ...")
        ok_count = err_count = 0
        for file_path in upload_files:
            try:
                client.upload_resource(file_path, root_path, timestamp)
                ok_count += 1
            except Exception as exc:
                print(f"\n  Fehler bei '{file_path.name}': {exc}")
                err_count += 1

        print("\n" + "=" * 62)
        print(f"  Ergebnis: {ok_count} erfolgreich  |  {err_count} Fehler")
        print("=" * 62)

    except RuntimeError as exc:
        print(f"\n  Fehler: {exc}", file=sys.stderr)
        sys.exit(1)
    except Exception as exc:
        print(f"\n  Unerwarteter Fehler: {exc}", file=sys.stderr)
        sys.exit(1)
    except KeyboardInterrupt:
        print("\nAbgebrochen.")


if __name__ == "__main__":
    main()