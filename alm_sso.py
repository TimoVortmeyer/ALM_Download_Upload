"""
alm_sso.py – SAML2 / NetIQ OSP / Keycloak SSO-Login
=====================================================
Wiederverwendbarer SSO-Login-Flow für Anwendungen, die NetIQ OSP
als Identity Broker und Keycloak als IdP nutzen.

    from alm_sso import build_session, saml_login

    session = build_session()
    saml_login(session, "https://app.example.com/start", user, password)
"""

# Standard-Bibliotheken
import re
import subprocess
import sys
from typing import Dict, Tuple
from urllib.parse import urljoin

# Externe Bibliotheken (werden bei Bedarf automatisch installiert)
import requests
from bs4 import BeautifulSoup
from requests.adapters import HTTPAdapter
from urllib3.exceptions import InsecureRequestWarning
from urllib3.util.retry import Retry

# --- Konfiguration und Initialisierung ---

# Warnungen vor unsicheren HTTPS-Anfragen (verify=False) unterdrücken
requests.packages.urllib3.disable_warnings(InsecureRequestWarning)

# Ein Standard-User-Agent, um wie ein normaler Browser auszusehen
CHROME_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36"
)


def _ensure_base_dependencies() -> None:
    """Stellt sicher, dass 'requests' und 'beautifulsoup4' installiert sind."""
    dependencies = {"requests": "requests", "bs4": "beautifulsoup4"}
    for import_name, package_name in dependencies.items():
        try:
            __import__(import_name)
        except ImportError:
            print(f"Paket '{package_name}' nicht gefunden - wird installiert ...")
            subprocess.check_call(
                [sys.executable, "-m", "pip", "install", package_name],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            )
            print(f"  '{package_name}' installiert.\n")


# Sicherstellen, dass die Abhängigkeiten beim Laden des Moduls vorhanden sind
_ensure_base_dependencies()


# --- Öffentliche Funktionen ---

def build_session(user_agent: str = "") -> requests.Session:
    """
    Erstellt und konfiguriert eine requests.Session mit Retry-Logik und Headern.
    """
    session = requests.Session()
    
    # Retry-Strategie für fehlgeschlagene Anfragen (z.B. bei temporären Server-Problemen)
    retries = Retry(total=3, backoff_factor=0.5, status_forcelist=[429, 502, 503, 504])
    adapter = HTTPAdapter(max_retries=retries)
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    
    # Standard-Header setzen, um eine Browser-Session zu imitieren
    session.headers.update({
        "User-Agent": user_agent or CHROME_USER_AGENT,
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "de-DE,de;q=0.9,en;q=0.8",
    })
    return session

# KORREKTUR: Die fehlende Funktion hier wieder einfügen.
def session_cookie_string(session: requests.Session) -> str:
    """Wandelt die Cookies einer Session in einen für die OTA API benötigten String um."""
    return "; ".join(f"{c.name}={c.value}" for c in session.cookies)


def saml_login(session: requests.Session, app_base_url: str,
               user: str, password: str, debug: bool = False) -> None:
    """
    Führt den vollständigen SAML2-SSO-Flow durch.
    Die authentifizierte Session hat danach die notwendigen Cookies.
    """
    # S1: Start des Auth-Flows durch Aufruf der App-URL [3].
    # Die App leitet zum Identity Broker (OSP) weiter, der ein SAMLRequest-Formular zurückgibt.
    print("  S1: Auth-Flow starten ...")
    resp = session.get(f"{app_base_url}/", allow_redirects=True, verify=False, timeout=30)
    resp.raise_for_status()
    _dbg_step(debug, "S1 – OSP-Seite (SAMLRequest)", resp, session)

    saml_req_fields = _form_fields(resp.text)
    if "SAMLRequest" not in saml_req_fields:
        raise RuntimeError(f"S1: SAMLRequest-Formular nicht gefunden auf {resp.url} [3]")

    # S2: Den SAMLRequest an den Identity Provider (Keycloak) senden [3].
    # Keycloak antwortet mit dem Login-Formular.
    print("  S2: SAMLRequest -> IdP ...")
    saml_req_url = _form_action(resp.text, resp.url)
    resp = _post_form(session, saml_req_url, saml_req_fields, "S2", debug)
    _dbg_step(debug, "S2 – Keycloak Login-Formular", resp, session)
    
    if not _has_pw(resp.text):
        raise RuntimeError(f"S2: Keycloak-Login-Formular nicht gefunden auf {resp.url} [3]")

    # S3: Benutzerdaten an das Keycloak-Login-Formular senden [3].
    # Keycloak prüft die Daten und gibt bei Erfolg ein SAMLResponse-Formular zurück.
    print("  S3: Credentials senden ...")
    user_f, pw_f = _find_user_pw_fields(resp.text)
    if not user_f or not pw_f:
        raise RuntimeError(f"S2: Login-Formularfelder nicht erkannt auf {resp.url}")

    login_fields = _form_fields(resp.text)
    login_fields[user_f] = user
    login_fields[pw_f] = password
    login_url = _form_action(resp.text, resp.url)
    
    resp = _post_form(session, login_url, login_fields, "S3", debug)
    _dbg_step(debug, "S3 – nach Credentials (SAMLResponse)", resp, session)

    # Prüfen, ob der Login fehlgeschlagen ist (z.B. falsches Passwort)
    if _has_pw(resp.text):
        err_msg = _find_error_message(resp.text)
        raise RuntimeError(f"Login fehlgeschlagen: {err_msg} [3]")

    saml_resp_fields = _form_fields(resp.text)
    if "SAMLResponse" not in saml_resp_fields:
        raise RuntimeError(f"S3: SAMLResponse nicht gefunden nach Login auf {resp.url}")

    # S4 & S5: Die SAMLResponse zurück an OSP senden und weitere Redirects/Formulare bearbeiten,
    # bis die finalen App-Cookies (LWSSO, QCSESSION etc.) gesetzt sind [3].
    print("  S4: SAMLResponse -> OSP ...")
    resp = _post_form(session, _form_action(resp.text, resp.url), saml_resp_fields, "S4", debug)
    _dbg_step(debug, "S4 – OSP-Zwischenformular", resp, session)
    
    print("  S5: OSP-Formulare verarbeiten ...")
    # OSP kann mehrere Zwischenschritte haben, die wir hier in einer Schleife abarbeiten
    for i in range(5): # Maximal 5 Schritte, um Endlosschleifen zu vermeiden
        form_fields = _form_fields(resp.text)
        form_action = _form_action(resp.text, resp.url)
        if form_fields and form_action and form_action != resp.url and not _has_pw(resp.text):
            label = f"S5.{i+1}"
            resp = _post_form(session, form_action, form_fields, label, debug)
            _dbg_step(debug, f"{label} - nach OSP-Formular", resp, session)
        else:
            break

    # Überprüfen, ob ALM-spezifische Cookies gesetzt wurden
    all_cookies = list(session.cookies.keys())
    alm_cookies = [c for c in all_cookies if any(x in c.upper() for x in ("LWSSO", "QCSESSION", "JSESSIONID", "XSRF"))]
    if alm_cookies:
        print(f"  SSO-Login erfolgreich. App-Cookies gefunden: {alm_cookies}")
    else:
        print(f"  SSO-Login abgeschlossen, aber keine ALM-spezifischen Cookies gefunden (Cookies: {all_cookies}).")


# --- Private Hilfsfunktionen ---

def _form_action(html: str, base_url: str) -> str:
    """Extrahiert die 'action'-URL aus einem <form>-Tag."""
    soup = BeautifulSoup(html, "html.parser")
    form = soup.find("form")
    action = (form.get("action") or "") if form else ""
    return urljoin(base_url, action) if action else base_url


def _form_fields(html: str) -> Dict[str, str]:
    """Extrahiert alle <input>-Felder aus einem HTML-Dokument."""
    fields = {}
    soup = BeautifulSoup(html, "html.parser")
    for inp in soup.find_all("input"):
        name = inp.get("name")
        if name:
            fields[name] = inp.get("value") or ""
    return fields


def _has_pw(html: str) -> bool:
    """Prüft, ob ein Passwort-Feld im HTML vorhanden ist."""
    soup = BeautifulSoup(html, "html.parser")
    return bool(soup.find("input", {"type": "password"}))


def _find_user_pw_fields(html: str) -> Tuple[str, str]:
    """Findet die 'name'-Attribute von Benutzer- und Passwortfeldern."""
    user_field = pw_field = ""
    soup = BeautifulSoup(html, "html.parser")
    for inp in soup.find_all("input"):
        name = inp.get("name", "")
        if not name:
            continue
        
        inp_type = (inp.get("type") or "text").lower()
        if inp_type == "password" and not pw_field:
            pw_field = name
        elif inp_type in ("text", "email") and not user_field:
            user_field = name
    return user_field, pw_field


def _find_error_message(html: str) -> str:
    """Versucht, eine sichtbare Fehlermeldung aus dem HTML zu extrahieren."""
    soup = BeautifulSoup(html, "html.parser")
    # Typische CSS-Klassen für Fehlermeldungen in Keycloak und anderen Systemen
    err_el = soup.find(class_=re.compile(r"alert|error|feedback|message|warning|pf-c-alert", re.I))
    return err_el.get_text(strip=True) if err_el else "(Keine spezifische Fehlermeldung gefunden)"


def _post_form(session: requests.Session, url: str, fields: Dict[str, str],
               label: str, debug: bool) -> requests.Response:
    """Sendet ein Formular via POST und gibt die Antwort zurück."""
    if debug:
        # Sensible Daten wie Passwörter für das Debug-Log maskieren
        safe_fields = {k: ("***" if "pass" in k.lower() else v) for k, v in fields.items()}
        print(f"  [SSO-DEBUG] POST {url}")
        print(f"  [SSO-DEBUG] Fields: {safe_fields}")

    resp = session.post(
        url,
        data=fields,
        allow_redirects=True,
        verify=False, # Notwendig für viele interne EDEKA-Umgebungen mit eigenen CAs
        timeout=30,
        headers={"Content-Type": "application/x-www-form-urlencoded"},
    )
    resp.raise_for_status()
    return resp


def _dbg_step(debug: bool, label: str, resp: requests.Response,
              session: requests.Session) -> None:
    """Gibt detaillierte Debugging-Informationen für einen SSO-Schritt aus."""
    if not debug:
        return

    soup = BeautifulSoup(resp.text, "html.parser")
    print(f"\n  [SSO-DEBUG] ── {label} ──")
    print(f"  [SSO-DEBUG] URL    : {resp.url}")
    print(f"  [SSO-DEBUG] HTTP   : {resp.status_code}")
    print(f"  [SSO-DEBUG] Cookies: {list(session.cookies.keys())}")

    inputs = soup.find_all("input")
    if inputs:
        print("  [SSO-DEBUG] Inputs :")
        for i in inputs:
            name = i.get("name", "")
            val = i.get("value") or ""
            # Passwörter und lange Tokens für die Ausgabe kürzen/maskieren
            if i.get("type") == "password" or "password" in name.lower():
                val = "***"
            elif len(val) > 80:
                val = val[:80] + "..."
            print(f"    name={name!r:25s}  type={i.get('type')!r:12s}  value={val!r}")
    else:
        # Wenn keine Inputs da sind, nur einen kurzen Textauszug zeigen
        body_text = soup.get_text(strip=True, separator=' ')
        print(f"  [SSO-DEBUG] Body   : {body_text[:200]!r}")
    print()
