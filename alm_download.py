#!/usr/bin/env python3
"""
alm_download.py – CLI zum Download von ALM Test-Resources
==========================================================
    python alm_download.py [Optionen]

    -s  --server            ALM-Server-URL        z.B. https://alm.example.com/qcbin
    -d  --domain            ALM-Domain
    -p  --project           ALM-Projekt
    -u  --user              Benutzername
    -w  --password          Passwort
    -r  --regex-Ressourcename Regex für ALM-Ressourcennamen
        --regex-Filename      Regex für Dateinamen aus dem ALM-Speicherpfad
    -o  --output-dir        Zielverzeichnis       z.B. C:\\temp
    -f  --alm-folder        ALM-Ordner (optional, leer = alle)
        --use-resource-name Datei lokal nach Ressourcenname benennen
        --exclude-file-regex Dateien anhand des ALM-Speicherpfads ausschließen
    -v  --verbose           Ausfuehrliche Ausgabe
        --dry-run           Nur auflisten, kein Download
        --sso-debug         SSO-Schrittdiagnose (nur bei Auth-Problemen)
"""

# Standard-Bibliotheken
import argparse
import configparser
import getpass
import ntpath
import re
import sys
from pathlib import Path

# Lokale Anwendungs-Module
from alm_client import ALMClient
from alm_sso import build_session, saml_login

# Globale Konstante für die Konfigurationsdatei
CONFIG_FILE = Path(__file__).parent / "alm_download_config.ini"


def _load_config() -> configparser.SectionProxy:
    """Lädt die Konfiguration aus der alm_config.ini Datei."""
    cfg = configparser.ConfigParser()
    if CONFIG_FILE.exists():
        cfg.read(CONFIG_FILE, encoding="utf-8")
    
    # Stellt sicher, dass der [alm] Abschnitt immer existiert
    if "alm" not in cfg:
        cfg["alm"] = {}
    return cfg["alm"]


def parse_args() -> argparse.Namespace:
    """Parst Kommandozeilen-Argumente und berücksichtigt Defaults aus der Config."""
    cfg = _load_config()
    p = argparse.ArgumentParser(
        description="Lädt Test-Ressourcen aus OpenText ALM (NetIQ OSP/SAML2 SSO).",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        allow_abbrev=False,
    )
    
    # Argumente mit Defaults aus der Config-Datei oder leeren Strings
    p.add_argument("-s", "--server",          default=cfg.get("server", ""))
    p.add_argument("-d", "--domain",          default=cfg.get("domain", ""))
    p.add_argument("-p", "--project",         default=cfg.get("project", ""))
    p.add_argument("-u", "--user",            default=cfg.get("user", ""))
    p.add_argument("-w", "--password",        default=cfg.get("password", ""))
    p.add_argument("-r", "--regex-Ressourcename", "--regex-ressourcename",
                   dest="regex", default=cfg.get("regex", ".*"),
                   help="Regex für den ALM-Ressourcennamen")
    p.add_argument("--regex-Filename", "--regex-filename", dest="regex_filename",
                   default=None, help="Regex für den Dateinamen aus dem ALM-Speicherpfad")
    p.add_argument("-o", "--output-dir",      default=cfg.get("output_dir", "./alm_downloads"))
    p.add_argument("-f", "--alm-folder",      default=cfg.get("alm_folder", ""))
    
    p.add_argument("--exclude-file-regex",   default=None, help="Regex zum Ausschließen von ALM-Speicherpfaden")

    # Boolean-Flags
    p.add_argument("--use-resource-name",     action="store_true", help="Benennt die lokale Datei nach dem Ressourcennamen [3]")
    p.add_argument("-v", "--verbose",         action="store_true", help="Aktiviert ausführliche Log-Ausgaben [3]")
    p.add_argument("--dry-run",               action="store_true", help="Listet nur Ressourcen auf, ohne sie herunterzuladen [3]")
    p.add_argument("--sso-debug",             action="store_true", help="Aktiviert detaillierte Debug-Ausgaben für den SSO-Flow [3]")
    
    return p.parse_args()


def main() -> None:
    """Hauptfunktion zur Steuerung des Download-Prozesses."""
    args = parse_args()

    # Interaktive Abfrage, falls Parameter nicht per CLI oder Config gesetzt sind
    server   = args.server   or input("ALM-Server-URL : ").strip()
    domain   = args.domain   or input("Domain         : ").strip()
    project  = args.project  or input("Projekt        : ").strip()
    user     = args.user     or input("Benutzername   : ").strip()
    password = args.password or getpass.getpass("Passwort       : ")

    # Regex vorab kompilieren, um Fehler frühzeitig zu erkennen
    try:
        pattern = re.compile(args.regex, re.IGNORECASE)
    except re.error as exc:
        print(f"Ungültiger Regex '{args.regex}': {exc}", file=sys.stderr)
        sys.exit(1)

    try:
        filename_pattern = (
            re.compile(args.regex_filename, re.IGNORECASE)
            if args.regex_filename is not None else None
        )
    except re.error as exc:
        print(f"Ungültiger Dateiname-Regex '{args.regex_filename}': {exc}", file=sys.stderr)
        sys.exit(1)

    try:
        exclude_pattern = (
            re.compile(args.exclude_file_regex, re.IGNORECASE)
            if args.exclude_file_regex is not None else None
        )
    except re.error as exc:
        print(f"Ungültiger Ausschluss-Regex '{args.exclude_file_regex}': {exc}", file=sys.stderr)
        sys.exit(1)

    # Stellt sicher, dass die Basis-URL korrekt (ohne /qcbin) ist für den SSO-Flow
    raw_server = server.rstrip("/")
    if raw_server.lower().endswith("/qcbin"):
        raw_server = raw_server[:-len("/qcbin")]
    alm_base = f"{raw_server}/qcbin"

    # --- Start der Ausgabe ---
    print("\n" + "=" * 62)
    print("  OpenText ALM - Test Resource Downloader (SAML2 SSO)")
    print("=" * 62)
    print(f"  ALM-Server  : {alm_base}")
    print(f"  Domain      : {domain}")
    print(f"  Projekt     : {project}")
    print(f"  Benutzer    : {user}")
    print(f"  Regex Ress. : {args.regex}")
    if filename_pattern is not None:
        print(f"  Regex Datei : {args.regex_filename}")
    print(f"  ALM-Ordner  : {args.alm_folder or '(alle)'}")
    print(f"  Zielordner  : {args.output_dir}")
    if args.use_resource_name:
        print("  Dateiname   : Ressourcenname")
    if exclude_pattern is not None:
        print(f"  Ausschluss  : {args.exclude_file_regex}")
    if args.dry_run:
        print("  Modus       : DRY-RUN (kein Download)")
    print("=" * 62 + "\n")

    # Erstellt eine session, die für alle HTTP-Anfragen wiederverwendet wird
    session = build_session()

    try:
        # Schritt 1: Authentifizierung via SAML2 SSO
        print("[1/4] SSO-Login (NetIQ OSP / SAML2) ...")
        saml_login(session, alm_base, user, password, debug=args.sso_debug)
        print()

        # Schritt 2: ALM-Session mit den erhaltenen Cookies aktivieren
        print("[2/4] ALM-Session aktivieren ...")
        client = ALMClient(session, server, domain, project, verbose=args.verbose)
        client.activate_alm_session()
        print()

        # Schritt 3: Alle Ressourcen aus dem ALM-Projekt laden
        print("[3/4] Lade Ressourcenliste ...")
        all_resources = client.list_resources(args.alm_folder)
        print(f"  {len(all_resources)} Ressource(n) im Repository gefunden")
        
        # Ressourcen anhand des Regex-Musters filtern
        matched = [r for r in all_resources if pattern.search(r["name"])]
        print(f"  {len(matched)} Ressource(n) entsprechen Regex '{args.regex}'")

        if filename_pattern is not None or exclude_pattern is not None:
            selected = []
            excluded_count = 0
            for resource in matched:
                storage_path = resource.get("storage_path")
                filename = ntpath.basename(storage_path) if storage_path else ""
                if not filename:
                    print(f"  Warnung: '{resource['name']}' übersprungen: Dateiname im ALM-Speicherpfad fehlt.")
                elif filename_pattern is not None and not filename_pattern.search(filename):
                    excluded_count += 1
                elif exclude_pattern is not None and exclude_pattern.search(storage_path):
                    excluded_count += 1
                else:
                    selected.append(resource)
            matched = selected
            print(f"  {excluded_count} Ressource(n) durch Dateifilter ausgeschlossen")
            print(f"  {len(matched)} Ressource(n) für den Download ausgewählt")
        print()

        if not matched:
            print("Keine passenden Ressourcen - Skript wird beendet.")
            return

        # Schritt 4: Die gefilterten Ressourcen herunterladen
        print("[4/4] Lade Ressourcen herunter ...")
        output_dir = Path(args.output_dir)
        if not args.dry_run:
            output_dir.mkdir(parents=True, exist_ok=True)

        ok_count = err_count = 0
        for resource in matched:
            try:
                client.download_resource(
                    resource,
                    output_dir,
                    use_resource_name=args.use_resource_name,
                    dry_run=args.dry_run,
                )
                ok_count += 1
            except Exception as exc:
                print(f"\n  Fehler bei '{resource['name']}': {exc}")
                err_count += 1

        # --- Zusammenfassung ---
        print("\n" + "=" * 62)
        print(f"  Ergebnis: {ok_count} erfolgreich  |  {err_count} Fehler")
        print("=" * 62)

    except RuntimeError as exc:
        print(f"\n  Fehler: {exc}", file=sys.stderr)
        sys.exit(1)
    except Exception as exc:
        # Fängt unerwartete Fehler ab
        print(f"\n  Unerwarteter Fehler: {exc}", file=sys.stderr)
        sys.exit(1)
    except KeyboardInterrupt:
        print("\nAbgebrochen.")


if __name__ == "__main__":
    main()