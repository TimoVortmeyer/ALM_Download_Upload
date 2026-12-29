# ALM Download & Upload

Python-Werkzeuge für den Download und Upload von Test-Ressourcen aus bzw. in OpenText ALM (Application Lifecycle Management).

Die Skripte verwenden einen SAML2-Login über NetIQ OSP und Keycloak sowie eine Kombination aus:

- ALM REST API für Sessions, Metadaten und Ordner
- OTA/COM-Schnittstelle (`TDApiOle80`) für Dateiinhalt und Versionsverwaltung

## Voraussetzungen

- Windows
- Python 3
- Verbindung zum ALM-Server
- Installierter OpenText ALM-Client bzw. OTA-Schnittstelle
- Berechtigungen zum Lesen oder Schreiben von Test-Ressourcen
- Optional: Zugriff auf `pywin32`

Die Python-Pakete `requests`, `beautifulsoup4` und unter Windows `pywin32` werden beim ersten Start der Skripte, sofern möglich, automatisch installiert.

## Installation

Projektverzeichnis öffnen und optional eine virtuelle Umgebung erstellen:

```powershell
cd C:\Users\5662440\Documents\ALM_Download_Upload
py -m venv .venv
.\.venv\Scripts\Activate.ps1
py -m pip install --upgrade pip
py -m pip install requests beautifulsoup4 pywin32
py -m pywin32_postinstall -install
```

Alternativ können die Skripte die benötigten Python-Pakete beim Start nachinstallieren.

## Konfiguration

Zugangsdaten können direkt über die Kommandozeile eingegeben oder in den lokalen INI-Dateien hinterlegt werden.

### Download

Datei: `alm_download_config.ini`

```ini
[alm]
server     = https://alm.example.com/qcbin
domain     =
project    =
user       =
password   =
regex      = .*
output_dir = ./alm_downloads
alm_folder =
```

### Upload

Datei: `alm_upload_config.ini`

```ini
[alm]
server     = https://alm.example.com/qcbin
domain     =
project    =
user       =
password   =
input_dir  = ./Resources
```

Die Speicherung von Passwörtern in INI-Dateien wird nicht empfohlen. Ohne konfigurierte Zugangsdaten fragt das jeweilige Skript Benutzername und Passwort interaktiv ab.

## Download von Ressourcen

Alle Ressourcen auflisten:

```powershell
py alm_download.py
```

Ressourcen anhand eines regulären Ausdrucks herunterladen:

```powershell
py alm_download.py --regex "TFD_.*" --output-dir C:\temp\alm_downloads
```

Nur Ressourcen aus einem bestimmten ALM-Unterordner herunterladen:

```powershell
py alm_download.py --alm-folder "Ordner_A/Unterordner"
```

Nur den Vorgang anzeigen, ohne Dateien zu erstellen:

```powershell
py alm_download.py --dry-run --verbose
```

Mit dem Ressourcennamen statt des Speicherpfadnamens speichern:

```powershell
py alm_download.py --use-resource-name
```

Bei Authentifizierungsproblemen:

```powershell
py alm_download.py --sso-debug
```

Der Dry-Run-Modus führt keine Dateioperationen aus. Der SSO-Debug-Modus darf nur bei Bedarf verwendet werden, da er SAML-Seiten und Formularwerte zur Diagnose ausgibt. Die Ausgabe maskiert bekannte Passwortfelder und lange Werte.

### Download-Optionen

| Option | Beschreibung |
|---|---|
| `-s`, `--server` | ALM-Server-URL |
| `-d`, `--domain` | ALM-Domain |
| `-p`, `--project` | ALM-Projekt |
| `-u`, `--user` | Benutzername |
| `-w`, `--password` | Passwort |
| `-r`, `--regex` | Regex zur Filterung der Ressourcennamen |
| `-o`, `--output-dir` | Lokales Zielverzeichnis |
| `-f`, `--alm-folder` | Optionaler ALM-Unterordner |
| `--use-resource-name` | Datei mit dem Ressourcenname benennen |
| `--dry-run` | Keine Dateien herunterladen |
| `-v`, `--verbose` | Ausführliche ALM-Ausgabe |
| `--sso-debug` | Detaillierte SSO-Diagnose |

## Upload von Ressourcen

Die lokale Wurzel muss den Namen `Resources` haben:

```text
Resources/
├── Ordner_A/
│   └── Testdaten.xlsx
└── Ordner_B/
    └── Unterordner/
        └── Export.xlsx
```

Die Aufbereitungslogik lautet:

- Unterordner werden im ALM angelegt, falls sie fehlen.
- Der ALM-Wurzelordner `Resources` muss bereits im Projekt existieren.
- Eine Datei `Ordner_A/Testdaten.xlsx` wird als Resource `Testdaten` angelegt oder aktualisiert.
- Jede aktualisierte oder neu angelegte Resource wird eingecheckt.
- Der Dateiname wird als Anhang bzw. als ALM-Speichername verwendet.

Dry-Run ausführen:

```powershell
py alm_upload.py --dry-run
```

Einen bestimmten lokalen Pfad hochladen:

```powershell
py alm_upload.py --input-dir C:\temp\Resources
```

Mit ausführlicher Ausgabe:

```powershell
py alm_upload.py --verbose
```

Bei Authentifizierungsproblemen:

```powershell
py alm_upload.py --sso-debug
```

### Upload-Optionen

| Option | Beschreibung |
|---|---|
| `-s`, `--server` | ALM-Server-URL |
| `-d`, `--domain` | ALM-Domain |
| `-p`, `--project` | ALM-Projekt |
| `-u`, `--user` | Benutzername |
| `-w`, `--password` | Passwort |
| `-i`, `--input-dir` | Lokales Wurzelverzeichnis; muss `Resources` heißen |
| `--dry-run` | Upload und Ordneränderungen nur anzeigen |
| `-v`, `--verbose` | Ausführliche ALM-Ausgabe |
| `--sso-debug` | Detaillierte SSO-Diagnose |

## Projektstruktur

```text
ALM_Download_Upload/
├── alm_download.py          Download-CLI
├── alm_download_config.ini  Standardkonfiguration für Downloads
├── alm_upload.py            Upload-CLI
├── alm_upload_config.ini    Standardkonfiguration für Uploads
├── alm_client.py            Gemeinsamer ALM REST/OTA-Client
├── alm_sso.py               SAML2-SSO-Implementierung
└── README.md
```

## Ablauf

### Download

1. Konfiguration oder Kommandozeilenargumente einlesen.
2. SAML2-Login durchführen.
3. ALM-REST-Sitzung aktivieren.
4. Ressourcen und Ordnerhierarchie laden.
5. Ressourcen anhand des Regex-Musters filtern.
6. Dateien über OTA herunterladen.

### Upload

1. Lokale `Resources`-Ordnerstruktur prüfen.
2. SAML2-Login durchführen.
3. ALM-REST-Sitzung aktivieren.
4. Fehlende ALM-Unterordner anlegen.
5. Neue Ressourcen erstellen oder bestehende Ressourcen aktualisieren.
6. Dateien über OTA hochladen und Ressourcen einchecken.

## Fehlerbehebung

### Passwort oder Benutzername werden nicht akzeptiert

- Benutzername und Passwort prüfen.
- `--sso-debug` verwenden.
- Prüfen, ob der Account für den SAML-/SSO-Login und das ALM-Projekt berechtigt ist.

### ALM-Root-Ordner `Resources` nicht gefunden

Der Ordner `Resources` muss im Zielprojekt bereits vorhanden sein. Der Upload legt diesen Root-Ordner nicht automatisch an.

### `pywin32` oder OTA nicht verfügbar

- Das Skript auf Windows ausführen.
- Den OpenText ALM-Client/OTA installieren.
- `pywin32` nachinstallieren:

```powershell
py -m pip install pywin32
py -m pywin32_postinstall -install
```

Die aktuelle Python-Version danach gegebenenfalls neu starten.

### Zertifikats- oder TLS-Probleme

Das Projekt verwendet derzeit für interne Umgebungen `verify=False` und deaktiviert damit die TLS-Zertifikatsprüfung. Für Produktionsumgebungen sollte die Überprüfung wieder aktiviert und das interne Zertifikat oder die CA vertrauenswürdig eingebunden werden.

### Keine passenden Download-Ressourcen

- Den Domain-/Projektnamen prüfen.
- Den ALM-Unterordner prüfen.
- Das Regex-Muster testen:

```powershell
py alm_download.py --regex ".*" --dry-run
```
