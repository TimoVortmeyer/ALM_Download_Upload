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
- Das Python-Paket `pywin32`

Die Python-Pakete `requests`, `beautifulsoup4` und unter Windows `pywin32` werden beim Start bei Bedarf automatisch installiert. Dafür muss `pip` verfügbar sein und Zugriff auf die Paketquelle haben.

## Installation

Projektverzeichnis öffnen und optional eine virtuelle Umgebung erstellen:

```powershell
cd 'C:\Pfad\zum\ALM_Download_Upload'
py -m venv .venv
.\.venv\Scripts\Activate.ps1
py -m pip install requests beautifulsoup4 pywin32
```

Alternativ können die Skripte die benötigten Python-Pakete beim Start nachinstallieren.

## Konfiguration

Die lokalen INI-Dateien werden nicht in Git versioniert und können anhand der
folgenden Beispiele angelegt werden. Werte lassen sich auch über die
Kommandozeile angeben.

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

Die Speicherung von Passwörtern in INI-Dateien und die Übergabe per
Kommandozeile werden nicht empfohlen. Ohne Passwort in der Konfiguration oder
Kommandozeile fragt das Skript beim ersten Login danach. Nach erfolgreicher
Anmeldung wird es für den jeweiligen ALM-Server und Benutzer in der Windows-
Anmeldeinformationsverwaltung für die aktuelle Windows-Anmeldesitzung gespeichert.
Alle drei Skripte verwenden diesen Eintrag; nach der Windows-Abmeldung wird er
gelöscht. Andere Prozesse in derselben Windows-Anmeldesitzung können darauf
zugreifen. Wird das gespeicherte Passwort abgelehnt, wird es erneut abgefragt.
Explizit übergebene oder konfigurierte Passwörter haben Vorrang und werden
nicht in diesem Sitzungsspeicher abgelegt.

## Download von Ressourcen

Alle Ressourcen auflisten:

```powershell
py alm_download.py --dry-run
```

Ressourcen anhand eines regulären Ausdrucks herunterladen:

```powershell
py alm_download.py --regex-Ressourcename "TFD_.*" --output-dir C:\temp\alm_downloads
```

Ressourcen ausschließen, deren Speicherpfad auf `.xls`, `.xlsx`, `.pdf` oder
`.csv` endet:

```powershell
py alm_download.py --regex-Filename '^(?!.*\.(xls|xlsx|pdf|csv)$).*' --dry-run
```

Zum Herunterladen `--dry-run` weglassen.

`--regex-Filename` filtert den Dateinamen aus dem von ALM gelieferten
`storage-path`; `--regex-Ressourcename` filtert den ALM-Ressourcennamen.
Beide Filter können kombiniert werden und unterscheiden nicht zwischen Groß-
und Kleinschreibung. `-r` ist die Kurzform für den Ressourcenfilter; die bisherige
Option `--regex` wurde entfernt. Der INI-Schlüssel `regex` bleibt gültig.
Bei Verwendung eines Dateifilters werden Ressourcen ohne Dateinamen im
Speicherpfad mit einer Warnung übersprungen.
Der Dateifilter bezieht sich auch bei `--use-resource-name` auf den ursprünglichen
Namen im ALM-Speicherpfad, nicht auf den umbenannten lokalen Dateinamen.
Ein Speicherpfad kann jedoch ein Verzeichnis mit mehreren Dateien bezeichnen.
In diesem Fall prüft der Filter nur den Verzeichnisnamen, nicht die Namen oder
Endungen der enthaltenen Dateien. Bestimmte Dateitypen lassen sich damit nicht
zuverlässig aus solchen Ressourcen ausschließen.
Mit `--dry-run` lässt sich die Auswahl vorab prüfen; dabei wird weiterhin eine
ALM-Verbindung aufgebaut.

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

Der Dry-Run-Modus lädt keine Dateien herunter, stellt aber eine ALM-Verbindung
her. Der SSO-Debug-Modus kann sensible SAML-Formularwerte ausgeben; seine
Ausgabe darf nicht ungeschützt weitergegeben werden.

### Download-Optionen

| Option | Beschreibung |
|---|---|
| `-s`, `--server` | ALM-Server-URL |
| `-d`, `--domain` | ALM-Domain |
| `-p`, `--project` | ALM-Projekt |
| `-u`, `--user` | Benutzername |
| `-w`, `--password` | Passwort |
| `-r`, `--regex-Ressourcename` | Regex zur Filterung der Ressourcennamen |
| `--regex-Filename` | Regex zur Filterung der Dateinamen aus dem ALM-Speicherpfad |
| `-o`, `--output-dir` | Lokales Zielverzeichnis |
| `-f`, `--alm-folder` | Optionaler ALM-Unterordner |
| `--use-resource-name` | Datei mit dem Ressourcenname benennen |
| `--exclude-file-regex` | Regex zum Ausschließen von ALM-Speicherpfaden |
| `--dry-run` | Keine Dateien herunterladen |
| `-v`, `--verbose` | Ausführliche ALM-Ausgabe |
| `--sso-debug` | Detaillierte SSO-Diagnose |

## Download von Business Components

`alm_download_components.py` exportiert die Skriptdateien automatisierter
Business Components über die ALM-OTA-Schnittstelle. Verknüpfte Application
Areas und andere externe Abhängigkeiten werden nicht mit exportiert.

Zuerst die Auswahl prüfen:

```powershell
py alm_download_components.py --component-id 47 --dry-run
```

Komponenten anhand von Name und ALM-Ordnerpfad auswählen:

```powershell
py alm_download_components.py --regex-name '^SAP_' --regex-folder 'Finance' --output-dir C:\temp\components
```

Die optionalen Filter `--component-id`, `--regex-name` und `--regex-folder`
werden bei gemeinsamer Angabe mit UND verknüpft. Regex-Muster unterscheiden
nicht zwischen Groß- und Kleinschreibung. Ohne Filter werden alle Komponenten
abgefragt; Komponenten ohne Skript werden übersprungen.

Die Ablage entspricht `Ziel\ALM-Ordner\ComponentID_Komponentenname\` und
enthält die von ALM gelieferten Skriptdateien einschließlich der
Unterverzeichnisse. Ein bereits vorhandenes
Komponentenverzeichnis wird nicht überschrieben; der Export dieser Komponente
wird als Fehler gemeldet. Bei Fehlern kann ein unvollständiges Verzeichnis
zurückbleiben.

Nach dem Download werden lokale Dateien `ObjectRepository.bdb` in den
Unterverzeichnissen automatisch zusätzlich als `ObjectRepository.xml` und
`ObjectRepository.tsr` im jeweiligen Verzeichnis exportiert. Die BDB bleibt
unverändert. Der Export erfordert eine lokale UFT-One-Installation mit
registrierter 32-Bit-COM-Komponente `Mercury.ObjectRepositoryUtil` und den
Windows Script Host. UFT muss nicht über die Oberfläche bedient werden.

**Experimentell:** Der direkte BDB-Export nach XML hat im getesteten Beispiel
funktioniert, ist aber von OpenText nicht unterstützt: Die Dokumentation von
[`ExportToXML`](https://admhelp.microfocus.com/uft/en/all/ObjRepUtil/Content/ObjectRepositoryUtil/REPOSITORYUTILLib~ObjectRepositoryUtil~ExportToXML.html)
sieht nur Shared Repositories (`.tsr`) vor. Eine vollständige Übernahme aller
Metadaten und Parameter ist nicht garantiert; XML und TSR sind nicht
nachweislich direkt in UiPath importierbar. Die ursprünglichen BDB-Dateien
deshalb aufbewahren und die Ergebnisse vor einer Migration prüfen.

Mit `--no-object-repository-export` lässt sich der zusätzliche Export
deaktivieren. `--dry-run` erzeugt auch keine Repository-Dateien.
Wenn ein Repository-Export fehlschlägt oder seine Zieldatei bereits existiert,
gilt die Komponente als fehlgeschlagen und das Skript endet mit Fehlercode 1.
Bereits heruntergeladene oder exportierte Dateien bleiben erhalten.

Verbindung und Anmeldung entsprechen dem Ressourcen-Download. Der optionale
INI-Schlüssel `component_output_dir` legt das Standardziel fest; andernfalls
wird `.\alm_components` verwendet.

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
├── alm_download_components.py  Business-Component-Export
├── export_object_repository.vbs  UFT-Repository-Export (32-Bit-COM)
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
py alm_download.py --regex-Ressourcename ".*" --dry-run
```
