"""
alm_client.py – ALM REST Client + OTA Download & Upload
========================================================
Setzt eine authentifizierte requests.Session voraus (z.B. von alm_sso.py).

Download-Verwendung:
    from alm_client import ALMClient

    client = ALMClient(session, server, domain, project)
    client.activate_alm_session()
    resources = client.list_resources(alm_folder="Ordner_A")
    for res in resources:
        client.download_resource(res, Path("C:/temp"))

Upload-Verwendung:
    from alm_client import ALMClient
    from pathlib import Path

    client = ALMClient(session, server, domain, project)
    client.activate_alm_session()
    client.ensure_folder_structure(Path("C:/temp/Resources"))
    client.upload_resource(Path("C:/temp/Resources/Ordner_A/Export.xlsx"),
                           Path("C:/temp/Resources"), timestamp)
"""

# Standard-Bibliotheken
import subprocess
import sys
import time
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Dict, List, Optional

# Lokale Anwendungs-Module
from alm_sso import session_cookie_string

# Externe Bibliotheken
import requests


# ------------------------------------------------------------------
# Konfiguration
# ------------------------------------------------------------------

RESOURCE_SUBTYPE = "Data table"
WRITE_DESCRIPTION_LOG = False

# ------------------------------------------------------------------

# Windows-spezifische Importe für die COM-Schnittstelle
HAS_WIN32 = False
if sys.platform == "win32":
    try:
        import win32com.client
        HAS_WIN32 = True
    except ImportError:
        pass


def _ensure_win32() -> None:
    """
    Stellt sicher, dass pywin32 installiert ist, wenn die Plattform Windows ist.
    Führt auch den notwendigen Post-Install-Schritt aus.
    """
    global HAS_WIN32

    if sys.platform != "win32" or HAS_WIN32:
        return

    print("Paket 'pywin32' nicht gefunden - wird installiert ...")
    try:
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", "pywin32"],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )
        _pywin32_postinstall()
        print("  'pywin32' installiert.\n")

        # Import nach der Installation erneut versuchen
        import win32com.client
        HAS_WIN32 = True
    except (subprocess.CalledProcessError, ImportError) as e:
        print(f"  Fehler bei der pywin32-Installation: {e}")
        print("  Bitte manuell ausführen: pip install pywin32")


def _pywin32_postinstall() -> None:
    """
    Führt das 'pywin32_postinstall.py -install' Skript aus.
    Dies ist für die Registrierung der COM-Objekte zwingend erforderlich.
    """
    import site
    candidates = [
        Path(p) / "Scripts" / "pywin32_postinstall.py"
        for p in site.getsitepackages() + [site.getusersitepackages()]
    ]
    script_path = next((c for c in candidates if c.exists()), None)

    if script_path:
        try:
            subprocess.check_call(
                [sys.executable, str(script_path), "-install"],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            )
            print("  pywin32 Post-Install abgeschlossen.")
        except subprocess.CalledProcessError:
            print("  Warnung: pywin32 Post-Install fehlgeschlagen.")
            print(f"  Bitte manuell ausführen: python \"{script_path}\" -install")
    else:
        print("  Warnung: pywin32_postinstall.py nicht gefunden.")
        print("  Bitte manuell ausführen: python <Python>\\Scripts\\pywin32_postinstall.py -install")


# Sicherstellen, dass win32com-Abhängigkeiten beim Modulstart geprüft werden
_ensure_win32()


# ------------------------------------------------------------------
# Hilfsfunktionen (Modul-Ebene)
# ------------------------------------------------------------------

def _xml_fields(entity: ET.Element) -> Dict[str, str]:
    """
    Extrahiert alle <Field>-Werte aus einem ALM XML-Entity.

    ALM speichert HTML-Felder (z.B. description) als gemischten Inhalt:
        <Value><p>Text</p><p>mehr</p></Value>
    ET.Element.text liefert dabei nur den Text *vor* dem ersten Child-Tag,
    also effektiv einen leeren String. Deshalb wird der vollständige innere
    Inhalt mit ET.tostring() rekonstruiert und anschließend die äußeren
    <Value>…</Value>-Tags entfernt.
    """
    fields = {}
    for field in entity.findall("Fields/Field"):
        name = field.get("Name", "")
        value_node = field.find("Value")
        if not name or value_node is None:
            continue
        # Vollständigen inneren Inhalt des <Value>-Knotens als String holen.
        # ET.tostring liefert z.B. b'<Value><p>...</p></Value>';
        # wir entfernen den äußeren Tag, um nur den Inhalt zu erhalten.
        raw_bytes = ET.tostring(value_node, encoding="unicode")
        # Äußere <Value>…</Value> bzw. <Value /> Tags entfernen
        inner = raw_bytes.strip()
        if inner == "<Value />" or inner == "<Value/>":
            fields[name] = ""
            continue
        if inner.startswith("<Value>"):
            inner = inner[len("<Value>"):]
        if inner.endswith("</Value>"):
            inner = inner[: -len("</Value>")]
        fields[name] = inner.strip()
    return fields


def _xml_escape(value: str) -> str:
    """Escapet Sonderzeichen für XML-Inhalte."""
    return (
        value
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace("\"", "&quot;")
        .replace("'", "&apos;")
    )


def _plain_to_html(text: str) -> str:
    """
    Kodiert einen mehrzeiligen Plaintext-String in das Format, das ALM im
    description-Feld via REST korrekt als Rich-Text rendert.

    ALM erwartet einen vollständigen HTML-Dokument-String als escaped Text
    innerhalb des <Value>-Knotens — mit <html><body>-Wrapper:
        <Value>&lt;html&gt;&lt;body&gt;&lt;p&gt;Zeile 1&lt;/p&gt;...&lt;/body&gt;&lt;/html&gt;</Value>

    Ohne den html/body-Wrapper zeigt ALM die <p>-Tags als Literaltext an.
    Leerzeilen werden weggelassen.
    """
    parts = []
    for line in text.splitlines():
        if line.strip():
            inner = (
                line
                .replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
            )
            parts.append(f"&lt;p&gt;{inner}&lt;/p&gt;")
    body = "".join(parts)
    return f"&lt;html&gt;&lt;body&gt;{body}&lt;/body&gt;&lt;/html&gt;"


def _html_to_plain(html: str) -> str:
    """
    Extrahiert lesbaren Plaintext aus dem ALM description-Feld.

    ALM liefert das Feld beim Lesen als escaped HTML-String, oft mit
    einem zusätzlichen <html><body>-Wrapper:
        &lt;html&gt;&lt;body&gt;&lt;p&gt;Zeile 1&lt;/p&gt;...&lt;/body&gt;&lt;/html&gt;

    Vorgehen:
      1. Entities dekodieren (&lt; → <, &gt; → > usw.)
      2. HTML-Block-Tags durch Zeilenumbrüche ersetzen
      3. Verbleibende Tags entfernen
      4. Entities ein zweites Mal dekodieren (für doppelt-encodierte Inhalte)
      5. Leerzeilen entfernen
    """
    if not html:
        return ""
    import re as _re

    def _decode_entities(s: str) -> str:
        s = s.replace("&nbsp;", "").replace("\xa0", "")
        s = s.replace("&lt;", "<").replace("&gt;", ">")
        s = s.replace("&quot;", '"').replace("&apos;", "'")
        s = s.replace("&amp;", "&")
        return s

    def _strip_html(s: str) -> str:
        s = _re.sub(r"<(?:br\s*/?>|/p>|/div>|/li>|/tr>|/body>|/html>)", "\n", s, flags=_re.IGNORECASE)
        s = _re.sub(r"<[^>]+>", "", s)
        return s

    decoded = _decode_entities(html)
    plain   = _strip_html(decoded)
    plain   = _decode_entities(plain)
    return "\n".join(line for line in plain.splitlines() if line.strip())


# ------------------------------------------------------------------
# Haupt-Client-Klasse
# ------------------------------------------------------------------

class ALMClient:
    """
    Client für die Interaktion mit der OpenText ALM REST API und OTA.
    Unterstützt sowohl den Download als auch den Upload von Test-Resources.
    """

    def __init__(self, session: requests.Session, server: str,
                 domain: str, project: str, verbose: bool = False):
        self.session = session
        self.server = server.rstrip("/")
        self.domain = domain
        self.project = project
        self.verbose = verbose

        # Basis-URL für alle API-Aufrufe konstruieren
        self.base = (f"{self.server}/qcbin" if not self.server.lower().endswith("/qcbin") else self.server)
        self.api = f"{self.base}/rest/domains/{domain}/projects/{project}"

        # Cache für Upload: ALM-Pfad-String -> Ordner-ID
        self._folder_id_cache:     Dict[str, str] = {}
        self._resource_subtype_id: Optional[str]  = None
        self._resource_type:       Optional[str]  = None
        self._current_user:        Optional[str]  = None

    def _log(self, msg: str) -> None:
        """Gibt eine Nachricht aus, wenn der verbose-Modus aktiv ist."""
        if self.verbose:
            print(f"  [ALM] {msg}")

    def _get_xml(self, url: str, params: dict = None, timeout: int = 30) -> requests.Response:
        """Führt eine GET-Anfrage aus und erwartet XML als Antwort."""
        return self.session.get(
            url, params=params, verify=False, timeout=timeout,
            headers={"Accept": "application/xml"}
        )

    def _xsrf_headers(self) -> Dict[str, str]:
        """Liest das XSRF-Token aus den Session-Cookies und gibt es als Header zurück.
        ALM verlangt diesen Header bei allen schreibenden Requests (POST, PUT)."""
        token = self.session.cookies.get("XSRF-TOKEN", "")
        if not token:
            # Fallback: andere übliche Cookie-Namen durchsuchen
            for cookie in self.session.cookies:
                if "xsrf" in cookie.name.lower() or "csrf" in cookie.name.lower():
                    token = cookie.value
                    break
        return {"X-XSRF-TOKEN": token} if token else {}

    def _post_xml(self, url: str, body: str, timeout: int = 30) -> requests.Response:
        """Führt eine POST-Anfrage mit XML-Body aus."""
        return self.session.post(
            url, data=body.encode("utf-8"), verify=False, timeout=timeout,
            headers={"Content-Type": "application/xml", "Accept": "application/xml",
                     **self._xsrf_headers()},
        )

    def _put_xml(self, url: str, body: str, timeout: int = 30) -> requests.Response:
        """Führt eine PUT-Anfrage mit XML-Body aus."""
        return self.session.put(
            url, data=body.encode("utf-8"), verify=False, timeout=timeout,
            headers={"Content-Type": "application/xml", "Accept": "application/xml",
                     **self._xsrf_headers()},
        )

    # ------------------------------------------------------------------
    # Session-Aktivierung
    # ------------------------------------------------------------------

    def activate_alm_session(self) -> None:
        """Aktiviert die REST-API-Session nach erfolgreichem SSO-Login."""
        # Dieser Schritt ist notwendig, um die SSO-Cookies für die REST-API zu registrieren.
        r_site = self.session.post(f"{self.base}/rest/site-session", verify=False, timeout=20)
        if r_site.status_code not in (200, 201):
            r_site.raise_for_status()
        self._log(f"site-session: {r_site.status_code}")

        # Eine kurze Pause kann die Stabilität bei manchen ALM-Versionen erhöhen
        time.sleep(1)

        # Verbindung zum Projekt herstellen, um die Session vollständig zu aktivieren
        r_proj = self.session.post(f"{self.api}/project-connect", verify=False, timeout=20)
        self._log(f"project-connect: {r_proj.status_code}")

        # Finale Prüfung, ob die Session aktiv ist
        r_check = self._get_xml(f"{self.base}/rest/is-authenticated")
        if r_check.status_code == 200:
            print("  ALM-REST-Session aktiv.")
        else:
            raise RuntimeError(f"Aktivierung der ALM-Session fehlgeschlagen (Status: {r_check.status_code})")

    # ------------------------------------------------------------------
    # Download: Ressourcen auflisten
    # ------------------------------------------------------------------

    def list_resources(self, alm_folder: str = "") -> List[Dict]:
        """Listet alle Test-Ressourcen auf, optional gefiltert nach einem ALM-Ordner."""
        resource_url = f"{self.api}/resources"
        self._log(f"Ressourcen-Endpunkt: {resource_url}")

        # Baut eine Map von Ordner-ID zu vollständigem Pfad auf
        folder_paths = self._build_folder_tree()
        self._log(f"Ordner-Baum mit {len(folder_paths)} Einträgen aufgebaut")

        resources = []
        page_size = 200
        start_index = 1

        while True:
            params = {"page-size": page_size, "start-index": start_index}
            r = self._get_xml(resource_url, params=params)
            r.raise_for_status()

            try:
                root = ET.fromstring(r.content)
            except ET.ParseError:
                break

            entities = root.findall(".//Entity")
            if not entities:
                break

            for entity in entities:
                fields = _xml_fields(entity)

                parent_id = fields.get("parent-id", "")

                # Rekonstruiert den Unterpfad aus der Ordner-Map (ohne "Resources/"-Präfix).
                # Fallback "" = direkt unter Resources.
                local_folder = folder_paths.get(parent_id, "")

                # Überspringen, wenn nach einem Ordner gefiltert wird und dieser nicht passt.
                # Prüft ob local_folder mit alm_folder beginnt (exakter Präfix-Match).
                if alm_folder:
                    normalized = alm_folder.strip("/")
                    if local_folder != normalized and not local_folder.startswith(normalized + "/"):
                        continue

                resources.append({
                    "id": fields.get("id", ""),
                    "name": fields.get("name", ""),
                    "storage_path": fields.get("storage-path", ""),
                    "local_folder": local_folder,
                })

            total_results = int(root.get("TotalResults", 0))
            if start_index + page_size - 1 >= total_results:
                break
            start_index += page_size

        return resources

    def _build_folder_tree(self) -> Dict[str, str]:
        """
        Lädt alle Ressourcen-Ordner und baut eine ID-zu-Pfad-Map auf.
        Gibt eine Map von Ordner-ID → Unterpfad unterhalb von 'Resources' zurück.
        Direkte Kinder von Resources erhalten als Wert ihren Namen ("Ordner_A"),
        der Root-Ordner Resources selbst erhält den leeren String ("").
        """
        r = self._get_xml(f"{self.api}/resource-folders", params={"page-size": 2000})
        if r.status_code != 200:
            self._log(f"Warnung: Ressourcen-Ordner konnten nicht geladen werden (Status: {r.status_code})")
            return {}

        try:
            root = ET.fromstring(r.content)
        except ET.ParseError:
            return {}

        # Schritt 1: Alle Ordner in eine Roh-Map laden
        raw_folders: Dict[str, Dict] = {}
        for entity in root.findall(".//Entity"):
            fields = _xml_fields(entity)
            fid = fields.get("id", "")
            if fid:
                raw_folders[fid] = {
                    "name": fields.get("name", ""),
                    "parent_id": fields.get("parent-id", ""),
                }

        # Schritt 2: Root-Ordner "Resources" identifizieren (kein parent oder parent nicht in Map)
        root_ids = {
            fid for fid, node in raw_folders.items()
            if not node["parent_id"] or node["parent_id"] not in raw_folders
        }

        # Schritt 3: Unterpfade rekursiv auflösen
        path_cache: Dict[str, str] = {}

        # Root-Ordner selbst → leerer String (= direkt unter Resources)
        for root_id in root_ids:
            path_cache[root_id] = ""

        def resolve_path(folder_id: str, depth: int = 0) -> str:
            if folder_id in path_cache:
                return path_cache[folder_id]
            if depth > 20 or folder_id not in raw_folders:
                return ""
            node = raw_folders[folder_id]
            parent_path = resolve_path(node["parent_id"], depth + 1)
            path = f"{parent_path}/{node['name']}" if parent_path else node["name"]
            path_cache[folder_id] = path
            return path

        for fid in raw_folders:
            resolve_path(fid)

        return path_cache

    # ------------------------------------------------------------------
    # Download: Ressource herunterladen (OTA)
    # ------------------------------------------------------------------

    def download_resource(self, resource: Dict, output_dir: Path,
                          use_resource_name: bool = False,
                          dry_run: bool = False) -> None:
        """Lädt eine einzelne Ressource via OTA COM API herunter."""
        res_id = resource["id"]
        storage_path = resource.get("storage_path") or resource["name"]

        # Dateinamen bestimmen: entweder der interne Name oder der Ressourcenname
        if use_resource_name:
            file_name = resource["name"] + Path(storage_path).suffix
        else:
            file_name = Path(storage_path).name

        # local_folder enthält nur den Unterpfad unterhalb von Resources
        # (z.B. "Ordner_A/Unterordner" oder "" für direkt unter Resources).
        # "Resources" wird explizit vorangestellt, damit output_dir/Resources/... entsteht.
        sub = resource["local_folder"]
        local_dir = (output_dir / "Resources" / sub if sub else output_dir / "Resources").resolve()
        local_file = local_dir / file_name

        display_path = f"Resources/{sub}/{file_name}" if sub else f"Resources/{file_name}"
        print(f"  -> {display_path}", end="", flush=True)

        if dry_run:
            print("  [DRY-RUN]")
            return

        local_dir.mkdir(parents=True, exist_ok=True)
        self._ota_download(res_id, local_dir, local_file)

    def _ota_download(self, res_id: str, local_dir: Path, local_file: Path) -> None:
        """
        Wrapper für den Download über die TDApiOle80 COM-Schnittstelle.
        Dies ist der einzige Teil, der zwingend Windows und einen installierten ALM Client benötigt.
        """
        if not HAS_WIN32:
            raise RuntimeError("pywin32 nicht installiert oder Plattform ist nicht Windows.")

        cookie_str = session_cookie_string(self.session)
        if not cookie_str:
            raise RuntimeError("Keine Session-Cookies – SSO-Login fehlgeschlagen?")

        qc = None
        try:
            # COM-Objekt für die ALM-Verbindung erstellen
            qc = win32com.client.Dispatch("TDApiOle80.TDConnection")

            # Mit den SSO-Cookies authentifizieren
            qc.InitConnectionWithCookies(self.base + "/", cookie_str)
            if not qc.Connected:
                raise RuntimeError("OTA: Verbindung zum Server mit Cookies fehlgeschlagen.")

            # Mit Domain und Projekt verbinden
            qc.Connect(self.domain, self.project)
            if not qc.ProjectConnected:
                raise RuntimeError(f"OTA: Verbindung zum Projekt '{self.project}' fehlgeschlagen.")

            # Ressource über ihre ID abrufen und herunterladen
            res_obj = qc.QCResourceFactory.Item(int(res_id))
            if res_obj is None:
                raise RuntimeError(f"OTA: Ressource mit ID {res_id} nicht gefunden.")

            # Download in das Zielverzeichnis
            res_obj.DownloadResource(str(local_dir), True)

            # Manchmal speichert ALM die Datei unter dem internen Namen.
            # Wir benennen sie hier um, falls nötig.
            downloaded_path = local_dir / res_obj.FileName
            if downloaded_path.exists() and downloaded_path != local_file:
                downloaded_path.rename(local_file)

            if local_file.is_dir():
                print("  (Verzeichnis)")
            else:
                size = local_file.stat().st_size if local_file.exists() else 0
                print(f"  ({size:,} Bytes)")

        except Exception as e:
            # Fehler aus der COM-Schnittstelle sind oft kryptisch
            raise RuntimeError(f"OTA Download Fehler: {e}") from e
        finally:
            # Verbindung sauber trennen, auch im Fehlerfall
            if qc:
                if qc.ProjectConnected:
                    qc.Disconnect()
                if qc.Connected:
                    qc.Logout()
                qc.ReleaseConnection()

    # ------------------------------------------------------------------
    # Upload: Ordnerstruktur sicherstellen
    # ------------------------------------------------------------------

    def ensure_folder_structure(self, root_path: Path) -> None:
        """
        Stellt sicher, dass alle Unterordner unterhalb von root_path
        im ALM als Resource-Ordner vorhanden sind. Legt fehlende Ordner an.
        Vorhandene Ordner werden wiederverwendet.

        Der Root-Ordner 'Resources' wird im ALM weder angelegt noch verändert –
        er muss im Projekt bereits vorhanden sein. Seine ID wird aus dem ALM gelesen.
        """
        # Bestehenden Ordnerbaum vom ALM laden und in _folder_id_cache speichern
        self._load_folder_cache()

        # Root-Ordner "Resources" muss im ALM vorhanden sein – wird nicht angelegt
        root_folder_id = self._folder_id_cache.get("Resources")
        if not root_folder_id:
            raise RuntimeError(
                "Ressourcen-Root-Ordner 'Resources' nicht im ALM gefunden. "
                "Bitte prüfen Sie, ob das Projekt einen Ressourcen-Bereich hat."
            )
        self._log(f"Root-Ordner 'Resources' gefunden: id={root_folder_id}")

        # Alle Unterverzeichnisse sortiert durchlaufen (Eltern vor Kindern)
        all_dirs = sorted(
            [p for p in root_path.rglob("*") if p.is_dir()],
            key=lambda p: len(p.parts),
        )

        for dir_path in all_dirs:
            # Relativen ALM-Pfad aufbauen: z.B. "Resources/Ordner_A/Unterordner"
            rel_parts = dir_path.relative_to(root_path.parent).parts
            alm_path = "/".join(rel_parts)

            if alm_path in self._folder_id_cache:
                self._log(f"Ordner vorhanden: {alm_path}")
                continue

            # Eltern-ID ermitteln
            parent_alm_path = "/".join(rel_parts[:-1])
            parent_id = self._folder_id_cache.get(parent_alm_path, root_folder_id)

            folder_id = self._ensure_single_folder(dir_path.name, parent_id=parent_id)
            self._folder_id_cache[alm_path] = folder_id
            print(f"  + Ordner angelegt: {alm_path}")

    def _load_folder_cache(self) -> None:
        """Lädt alle vorhandenen Ressourcen-Ordner und befüllt _folder_id_cache."""
        r = self._get_xml(f"{self.api}/resource-folders", params={"page-size": 2000})
        if r.status_code != 200:
            self._log(f"Warnung: Ordner konnten nicht geladen werden ({r.status_code})")
            return

        try:
            root = ET.fromstring(r.content)
        except ET.ParseError:
            return

        raw_folders: Dict[str, Dict] = {}
        for entity in root.findall(".//Entity"):
            fields = _xml_fields(entity)
            fid = fields.get("id", "")
            if fid:
                raw_folders[fid] = {
                    "name": fields.get("name", ""),
                    "parent_id": fields.get("parent-id", ""),
                }

        # Vollständige Pfade rekursiv auflösen und in den Cache schreiben
        path_cache: Dict[str, str] = {}

        def resolve(fid: str, depth: int = 0) -> str:
            if fid in path_cache:
                return path_cache[fid]
            if depth > 20 or fid not in raw_folders:
                return "Resources"
            node = raw_folders[fid]
            pid = node["parent_id"]
            if pid and pid in raw_folders:
                path = f"{resolve(pid, depth + 1)}/{node['name']}"
            else:
                path = f"Resources/{node['name']}"
            path_cache[fid] = path
            return path

        for fid in raw_folders:
            path = resolve(fid)
            self._folder_id_cache[path] = fid
            # Root-Ordner "Resources" selbst erfassen
            if not raw_folders[fid]["parent_id"] or raw_folders[fid]["parent_id"] not in raw_folders:
                self._folder_id_cache["Resources"] = fid

        self._log(f"Ordner-Cache aufgebaut: {len(self._folder_id_cache)} Einträge")

    def _ensure_single_folder(self, name: str, parent_id: str) -> str:
        """
        Legt einen Unterordner mit dem gegebenen Namen unter parent_id an,
        falls er noch nicht existiert. Gibt die Ordner-ID zurück.
        """
        # Unterordner anlegen
        body = (
            "<Entity Type=\"resource-folder\">"
            "<Fields>"
            f"<Field Name=\"name\"><Value>{_xml_escape(name)}</Value></Field>"
            f"<Field Name=\"parent-id\"><Value>{parent_id}</Value></Field>"
            "</Fields>"
            "</Entity>"
        )
        r = self._post_xml(f"{self.api}/resource-folders", body)
        if r.status_code in (200, 201):
            try:
                root = ET.fromstring(r.content)
                fields = _xml_fields(root)
                fid = fields.get("id", "")
                if fid:
                    return fid
            except ET.ParseError:
                pass
        # Fallback: Ordner existiert möglicherweise bereits → ID per GET holen
        r2 = self._get_xml(
            f"{self.api}/resource-folders",
            params={"query": f"{{name['{name}']; parent-id['{parent_id}']}}"},
        )
        if r2.status_code == 200:
            try:
                root2 = ET.fromstring(r2.content)
                for entity in root2.findall(".//Entity"):
                    fields = _xml_fields(entity)
                    if fields.get("name", "").lower() == name.lower():
                        return fields["id"]
            except ET.ParseError:
                pass
        raise RuntimeError(
            f"Ordner '{name}' konnte nicht angelegt oder gefunden werden (HTTP {r.status_code})."
        )

    # ------------------------------------------------------------------
    # Upload: Ressource hochladen (REST + OTA)
    # ------------------------------------------------------------------

    def upload_resource(self, file_path: Path, root_path: Path, timestamp: str) -> None:
        """
        Lädt eine einzelne Datei als Test Resource in ALM hoch.

        - Ressourcenname = Dateiname ohne Endung  (z.B. "Testdaten")
        - storage-path   = Dateiname mit Endung   (z.B. "Testdaten.xlsx")
        - Neue Resource    : Metadaten-Entity anlegen + Datei per OTA hochladen
        - Vorhandene Resource: vorhandene ID nutzen + Datei per OTA als neue Version hochladen
        - Abschluss: Resource einchecken mit Kommentar "Auto-Import <timestamp>"
        """
        resource_name = file_path.stem

        # ALM-Ordnerpfad ermitteln – identische Logik wie in ensure_folder_structure:
        # relative_to(root_path.parent) liefert z.B. ('Resources', 'Ordner_A') für
        # root_path = C:\Temp\Resources und file_path = C:\Temp\Resources\Ordner_A\Test.xlsx
        # → alm_folder_path = "Resources/Ordner_A"  (übereinstimmend mit Cache-Keys)
        rel_parts = file_path.parent.relative_to(root_path.parent).parts
        alm_folder_path = "/".join(rel_parts)

        folder_id = self._folder_id_cache.get(alm_folder_path)
        if not folder_id:
            raise RuntimeError(
                f"Ordner-ID für '{alm_folder_path}' nicht im Cache – "
                "ensure_folder_structure() muss zuerst aufgerufen werden."
            )

        print(f"  -> {alm_folder_path}/{resource_name}", end="", flush=True)

        # Prüfen ob Resource bereits existiert
        existing_id = self._find_resource_id(resource_name, folder_id)

        if existing_id:
            self._log(f" [UPDATE id={existing_id}]")
            self._ota_update_and_checkin(existing_id, file_path, timestamp)
        else:
            self._log(" [NEU]")
            new_id = self._create_resource_entity(resource_name, folder_id, file_path.name)
            self._ota_update_and_checkin(new_id, file_path, timestamp)

        size = file_path.stat().st_size
        print(f"  ({size:,} Bytes)")

    def _find_resource_id(self, name: str, folder_id: str) -> Optional[str]:
        """Sucht eine vorhandene Test Resource per Name und Ordner-ID."""
        r = self._get_xml(
            f"{self.api}/resources",
            params={"query": f"{{name['{name}']; parent-id['{folder_id}']}}"},
        )
        if r.status_code != 200:
            return None
        try:
            root = ET.fromstring(r.content)
            for entity in root.findall(".//Entity"):
                fields = _xml_fields(entity)
                if (fields.get("name", "").lower() == name.lower()
                        and fields.get("parent-id", "") == folder_id):
                    return fields.get("id")
        except ET.ParseError:
            pass
        return None


    def _get_resource_description(self, res_id: str) -> str:
        """
        Liest das description-Feld einer Resource per GET und gibt es als
        Plaintext zurueck (HTML wird automatisch dekodiert).
        """
        r = self._get_xml(f"{self.api}/resources/{res_id}", params={"fields": "description"})
        if r.status_code != 200:
            self._log(f"_get_resource_description: GET fehlgeschlagen (HTTP {r.status_code})")
            return ""
        try:
            root = ET.fromstring(r.content)
            fields = _xml_fields(root)
            raw = fields.get("description", "")
            plain = _html_to_plain(raw)
            self._log(f"Bestehende description (plain): {plain[:120]!r}")
            return plain
        except ET.ParseError:
            return ""

    def _get_version_count(self, res_id: str) -> int:
        """
        Gibt die Anzahl der bereits vorhandenen Versionen einer Resource zurueck.
        Liest GET /resources/{id}/versions und zaehlt die Entity-Eintraege.
        Gibt 0 zurueck wenn der Request fehlschlaegt.
        """
        r = self._get_xml(f"{self.api}/resources/{res_id}/versions")
        if r.status_code != 200:
            self._log(f"_get_version_count: GET fehlgeschlagen (HTTP {r.status_code})")
            return 0
        try:
            root = ET.fromstring(r.content)
            count = len(root.findall(".//Entity"))
            self._log(f"Versionszaehler: {count} vorhandene Version(en) fuer id={res_id}")
            return count
        except ET.ParseError:
            return 0

    def _get_current_user(self) -> str:
        """Ermittelt den eingeloggten Benutzernamen (max 60 Zeichen, gecacht)."""
        if self._current_user is not None:
            return self._current_user
        r = self._get_xml(f"{self.base}/rest/current-user")
        if r.status_code == 200:
            try:
                root = ET.fromstring(r.content)
                user = root.get("Name") or root.get("name") or ""
                if not user:
                    fields = _xml_fields(root)
                    user = fields.get("name", "") or fields.get("login-name", "")
                user = user.strip()
                if user:
                    self._current_user = user[:60]
                    self._log(f"Benutzer (current-user): {self._current_user!r}")
                    return self._current_user
            except ET.ParseError:
                pass
        for cookie in self.session.cookies:
            if cookie.name.lower() in ("qcsession", "almsessionid"):
                v = cookie.value.strip()
                if v and "=" not in v and len(v) <= 60:
                    self._current_user = v
                    self._log(f"Benutzer (Cookie {cookie.name}): {v!r}")
                    return self._current_user
        import os
        for env_var in ("USERNAME", "USER", "LOGNAME"):
            username = os.environ.get(env_var, "").strip()
            if username and len(username) <= 60:
                self._current_user = username
                self._log(f"Benutzer (Umgebung {env_var}): {username!r}")
                return self._current_user
        self._log("Warnung: Benutzername nicht ermittelbar")
        self._current_user = ""
        return ""

    def _get_resource_subtype_id(self) -> str:
        if self._resource_subtype_id:
            return self._resource_subtype_id
        self._resource_subtype_id = RESOURCE_SUBTYPE
        return self._resource_subtype_id

    def _get_resource_type(self) -> str:
        return self._resource_type or ""

    def _create_resource_entity(self, name: str, folder_id: str, filename: str) -> str:
        """Legt eine neue Test Resource per REST an mit allen Pflichtfeldern."""
        subtype_id    = self._get_resource_subtype_id()
        current_user  = self._get_current_user()
        resource_type = self._get_resource_type()
        self._log(f"subtype-id: {subtype_id!r}, owner: {current_user!r}, Type: {resource_type!r}")

        owner_field = (
            f'<Field Name="owner"><Value>{_xml_escape(current_user)}</Value></Field>'
            if current_user else ""
        )
        type_field = (
            f'<Field Name="Type"><Value>{_xml_escape(resource_type)}</Value></Field>'
            if resource_type else ""
        )
        body = (
            '<Entity Type="resource"><Fields>'
            f'<Field Name="name"><Value>{_xml_escape(name)}</Value></Field>'
            f'<Field Name="parent-id"><Value>{folder_id}</Value></Field>'
            f'<Field Name="storage-path"><Value>{_xml_escape(filename)}</Value></Field>'
            f'<Field Name="subtype-id"><Value>{_xml_escape(subtype_id)}</Value></Field>'
            '<Field Name="location-type"><Value>0</Value></Field>'
            f'{type_field}'
            f'{owner_field}'
            '</Fields></Entity>'
        )
        r = self._post_xml(f"{self.api}/resources", body)
        if r.status_code not in (200, 201):
            raise RuntimeError(
                f"Resource '{name}' konnte nicht angelegt werden "
                f"(HTTP {r.status_code}): {r.text[:200]}"
            )
        try:
            root = ET.fromstring(r.content)
            fields = _xml_fields(root)
            res_id = fields.get("id", "")
            if not res_id:
                raise ValueError("Keine ID in der Antwort")
            self._log(f"Resource angelegt: id={res_id}")
            return res_id
        except (ET.ParseError, ValueError) as e:
            raise RuntimeError(f"Antwort beim Anlegen der Resource nicht parsebar: {e}") from e

    def _ota_update_and_checkin(self, res_id: str, file_path: Path, timestamp: str) -> None:
        """
        Lädt die Datei vollständig via REST hoch und checkt die Resource ein.

        Schritte:
            1. POST /resources/{id}/versions/check-out      → Resource auschecken
            2. OTA FileName + UploadResource()              → Datei hochladen
            3. description akkumulieren (GET → vorne anhängen → PUT)
            4. POST /resources/{id}/versions/check-in       → einchecken
        """
        checkin_comment = f"Auto-Import {timestamp}"
        checkout_url    = f"{self.api}/resources/{res_id}/versions/check-out"
        checkin_url     = f"{self.api}/resources/{res_id}/versions/check-in"

        # Schritt 1: Checkout
        r = self.session.post(checkout_url, verify=False, timeout=30,
                              headers={"Accept": "application/xml", **self._xsrf_headers()})
        if r.status_code not in (200, 201):
            raise RuntimeError(f"REST Checkout fehlgeschlagen (HTTP {r.status_code}): {r.text[:200]}")
        self._log(f"REST Checkout erfolgreich: id={res_id}")

        qc = None
        try:
            if not HAS_WIN32:
                raise RuntimeError("pywin32 nicht verfügbar")
            import win32com.client as _w32
            import shutil, tempfile
            cookie_str = session_cookie_string(self.session)
            qc = _w32.Dispatch("TDApiOle80.TDConnection")
            qc.InitConnectionWithCookies(self.base + "/", cookie_str)
            qc.Connect(self.domain, self.project)
            res_obj = qc.QCResourceFactory.Item(int(res_id))

            # Dateinamen aktualisieren (nur reiner Dateiname, kein Pfad)
            res_obj.FileName = file_path.name
            res_obj.Post()
            self._log(f"FileName gesetzt und gespeichert: {file_path.name!r}")

            # Dateiinhalt hochladen: temporäres Verzeichnis mit der Datei unter neuem Namen
            tmp_dir = Path(tempfile.mkdtemp())
            try:
                shutil.copy2(file_path, tmp_dir / file_path.name)
                res_obj.UploadResource(str(tmp_dir), True)
                self._log(f"UploadResource erfolgreich: {file_path.name}")
            finally:
                shutil.rmtree(tmp_dir, ignore_errors=True)

        except Exception as e:
            if qc and qc.ProjectConnected:
                qc.Disconnect()
            if qc and qc.Connected:
                qc.Logout()
            try:
                qc.ReleaseConnection()
            except Exception:
                pass
            # Rollback
            self.session.post(checkin_url, verify=False, timeout=30,
                              headers={"Accept": "application/xml", **self._xsrf_headers()})
            raise RuntimeError(f"Datei-Upload Fehler: {e}") from e

        if qc.ProjectConnected:
            qc.Disconnect()
        if qc.Connected:
            qc.Logout()
        qc.ReleaseConnection()

        # Schritt 3: Checkin – nur wenn Resource noch ausgecheckt ist
        r_status = self._get_xml(f"{self.api}/resources/{res_id}",
                                 params={"fields": "vc-status,check-out-user-name"})
        checked_out = False
        if r_status.status_code == 200:
            try:
                fields = _xml_fields(ET.fromstring(r_status.content))
                vc_status = fields.get("vc-status", "")
                self._log(f"vc-status nach Upload: {vc_status!r}")
                checked_out = (vc_status != "Checked In")
            except ET.ParseError:
                checked_out = True
        else:
            checked_out = True

        if checked_out:
            # ----------------------------------------------------------------
            # Description-Versionsverlauf akkumulieren
            # ----------------------------------------------------------------
            # ALM überschreibt description beim Checkin nicht automatisch.
            # Wir lesen den bestehenden Wert, stellen den neuen Eintrag vorne
            # an und schreiben den zusammengesetzten Text zurück.
            # So entsteht ein dauerhafter, lesbarer Verlauf im description-Feld.
            if WRITE_DESCRIPTION_LOG:
                existing_desc = self._get_resource_description(res_id)

                # Versionsnummer aus der echten ALM-Versionshistorie lesen.
                # GET /versions zaehlt alle bisherigen Checkins – das ist die
                # zuverlaessigere Quelle als ein Regex auf dem description-Feld.
                # Nach diesem Checkin wird es version_count + 1 sein.
                version_count = self._get_version_count(res_id)
                new_version = version_count + 1

                new_entry = f"Auto-Import {timestamp} - ALM Version {new_version}"
                combined_desc = f"{new_entry}\n{existing_desc}".strip() if existing_desc else new_entry

                r_desc = self._put_xml(
                    f"{self.api}/resources/{res_id}",
                    (
                        "<Entity Type=\"resource\">"
                        "<Fields>"
                        f"<Field Name=\"description\"><Value>"
                        f"{_plain_to_html(combined_desc)}"
                        f"</Value></Field>"
                        "</Fields>"
                        "</Entity>"
                    ),
                )
                self._log(
                    f"description aktualisiert (HTTP {r_desc.status_code}): "
                    f"Version {new_version}, {len(combined_desc)} Zeichen"
                )
                if r_desc.status_code not in (200, 201):
                    self._log(
                        f"Warnung: description konnte nicht gesetzt werden "
                        f"(HTTP {r_desc.status_code}): {r_desc.text[:200]}"
                    )

            # Checkin-Kommentar (transient, erscheint im Versions-Tab) separat setzen.
            # ALM ist bei diesem Feldnamen leider inkonsistent – wir probieren bekannte Varianten.
            r = self.session.post(
                checkin_url,
                verify=False, timeout=30,
                headers={"Accept": "application/xml", **self._xsrf_headers()},
            )
            if r.status_code not in (200, 201):
                raise RuntimeError(f"REST Checkin fehlgeschlagen (HTTP {r.status_code}): {r.text[:200]}")
        else:
            self._log("Resource bereits eingecheckt")