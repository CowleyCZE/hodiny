"""MCP server pro aplikaci Hodiny.

Umožňuje AI klientům (Claude Desktop, Cursor, Gemini CLI, ...) používat
aplikaci Hodiny přes Model Context Protocol. Server je tenký HTTP wrapper
nad REST API aplikace (`/api/v1/*`) – veškerá logika, validace, zámky
i audit zůstávají ve Flask aplikaci.

Spuštění:
    python mcp_server.py          # stdio transport (pro desktopové AI klienty)

Konfigurace (proměnné prostředí):
    HODINY_MCP_BASE_URL   – URL běžící aplikace (default: http://localhost:5000)
    HODINY_MCP_TOKEN      – API token, pokud aplikace vyžaduje HODINY_API_TOKEN

Závislosti: `pip install -r requirements-mcp.txt`
Ukázka konfigurace klienta: sekce MCP v README.md
"""

import json
import os
import urllib.error
import urllib.parse
import urllib.request

from mcp.server.fastmcp import FastMCP

BASE_URL = os.environ.get("HODINY_MCP_BASE_URL", "http://localhost:5000").rstrip("/")
API_TOKEN = os.environ.get("HODINY_MCP_TOKEN", "")
TIMEOUT = int(os.environ.get("HODINY_MCP_TIMEOUT", "60"))

mcp = FastMCP("hodiny")


def _build_url(path, params=None):
    """Sestaví URL na REST API aplikace včetně volitelných query parametrů."""
    url = f"{BASE_URL}/api/v1{path}"
    if params:
        clean = {k: v for k, v in params.items() if v not in (None, "", 0)}
        if clean:
            url = f"{url}?{urllib.parse.urlencode(clean)}"
    return url


def _api_call(method, path, params=None, payload=None):
    """Zavolá REST API aplikace a vrátí odpověď jako JSON text."""
    request = urllib.request.Request(
        _build_url(path, params),
        data=json.dumps(payload).encode("utf-8") if payload is not None else None,
        method=method,
        headers={"Content-Type": "application/json"},
    )
    if API_TOKEN:
        request.add_header("X-API-Token", API_TOKEN)
    try:
        with urllib.request.urlopen(request, timeout=TIMEOUT) as response:
            return response.read().decode("utf-8")
    except urllib.error.HTTPError as error:
        body = error.read().decode("utf-8", errors="replace")
        return json.dumps(
            {"success": False, "http_status": error.code, "error": body},
            ensure_ascii=False,
        )
    except urllib.error.URLError as error:
        return json.dumps(
            {
                "success": False,
                "error": f"Nelze se připojit k aplikaci na {BASE_URL} – je spuštěná? ({error.reason})",
            },
            ensure_ascii=False,
        )


def _get(path, params=None):
    """GET volání API."""
    return _api_call("GET", path, params=params)


def _post(path, payload=None, params=None):
    """POST volání API."""
    return _api_call("POST", path, params=params, payload=payload or {})


@mcp.tool()
def zdravi() -> str:
    """Zkontroluje dostupnost aplikace Hodiny a jejích služeb."""
    return _get("/health")


@mcp.tool()
def seznam_zamestnancu() -> str:
    """Vrátí seznam všech zaměstnanců a kteří jsou vybraní pro zápis."""
    return _get("/employees")


@mcp.tool()
def vybrani_zamestnanci() -> str:
    """Vrátí seznam aktuálně vybraných zaměstnanců, za které se zapisuje docházka."""
    return _get("/employees/selected")


@mcp.tool()
def nastav_vybrane_zamestnance(zamestnanci: list[str]) -> str:
    """Nastaví zaměstnance, za které se bude zapisovat docházka.

    Args:
        zamestnanci: Seznam jmen zaměstnanců (přesná jména ze seznamu zaměstnanců).
    """
    return _post("/employees/selected", {"employees": zamestnanci})


@mcp.tool()
def zapis_dochazku(
    datum: str,
    start_time: str = "",
    end_time: str = "",
    pauza_hodin: str = "1.0",
    volny_den: bool = False,
    poznamka: str = "",
) -> str:
    """Zapíše pracovní dobu vybraným zaměstnancům do Excel evidence.

    Args:
        datum: Datum zápisu ve formátu YYYY-MM-DD.
        start_time: Čas příchodu HH:MM (povinné, pokud není volný den).
        end_time: Čas odchodu HH:MM (musí být později než příchod).
        pauza_hodin: Délka přestávky v hodinách (0–4).
        volny_den: True pro zápis volna/svátku (pak se časy neuvádějí).
        poznamka: Volitelný popis práce.
    """
    return _post(
        "/time-entry",
        {
            "date": datum,
            "start_time": start_time or None,
            "end_time": end_time or None,
            "lunch_duration": pauza_hodin,
            "is_free_day": volny_den,
            "notes": poznamka,
        },
    )


@mcp.tool()
def zaznamy_tydna(tyden: int = 0, zamestnanec: str = "") -> str:
    """Vrátí tabulku zapsané docházky pro aktuální nebo zvolený týden.

    Args:
        tyden: Číslo ISO týdne; 0 = aktuální týden.
        zamestnanec: Volitelné jméno zaměstnance pro filtrování řádků.
    """
    return _get("/time-entries", {"week": tyden or None, "employee": zamestnanec or None})


@mcp.tool()
def mesicni_statistika(mesic: int = 0, rok: int = 0) -> str:
    """Vrátí statistiky odpracovaných hodin a volných dnů za zvolený měsíc.

    Args:
        mesic: Číslo měsíce 1–12; 0 = aktuální měsíc.
        rok: Rok; 0 = aktuální rok.
    """
    params = {"month": mesic or None, "year": rok or None}
    return _get("/statistics/monthly", params)


@mcp.tool()
def kontrolni_vyzvy() -> str:
    """Vrátí kontrolní upozornění na chybějící nebo podezřelé zápisy v aktuálním měsíci."""
    return _get("/issues")


@mcp.tool()
def stav_excelu() -> str:
    """Vrátí stav Excel souborů (existenci, velikost, poslední změnu)."""
    return _get("/excel/status")


@mcp.tool()
def stav_turnusu() -> str:
    """Vrátí aktivní turnus a seznam všech turnusů (pracovních nasazení)."""
    return _get("/turnus")


@mcp.tool()
def zalozeni_turnusu(
    nazev: str,
    datum_start: str,
    datum_konec: str = "",
    firma: str = "",
    mesto: str = "",
) -> str:
    """Založí nový turnus (pracovní nasazení) a soubor evidence.

    Args:
        nazev: Název turnusu.
        datum_start: Datum začátku YYYY-MM-DD (pondělí startovního týdne).
        datum_konec: Volitelné datum konce YYYY-MM-DD.
        firma: Volitelný název firmy.
        mesto: Volitelné město.
    """
    return _post(
        "/turnus/start",
        {
            "name": nazev,
            "start_date": datum_start,
            "end_date": datum_konec or None,
            "firma": firma,
            "mesto": mesto,
        },
    )


@mcp.tool()
def ukonceni_turnusu(turnus_id: str = "", datum_konec: str = "") -> str:
    """Ukončí běžící turnus.

    Args:
        turnus_id: Volitelné ID turnusu; prázdné = aktuálně aktivní turnus.
        datum_konec: Volitelné datum ukončení YYYY-MM-DD.
    """
    return _post(
        "/turnus/close",
        {"turnus_id": turnus_id or None, "end_date": datum_konec or None},
    )


@mcp.tool()
def nastaveni() -> str:
    """Vrátí aktuální nastavení aplikace (výchozí časy, přestávka, projekt apod.)."""
    return _get("/settings")


@mcp.tool()
def uloz_nastaveni(nastaveni_zmeny: dict[str, object]) -> str:
    """Uloží vybrané klíče nastavení aplikace (např. start_time, end_time, lunch_duration).

    Args:
        nastaveni_zmeny: Slovník klíč–hodnota k uložení (časy ve formátu HH:MM).
    """
    return _post("/settings", nastaveni_zmeny)


@mcp.tool()
def stav_synchronizace() -> str:
    """Vrátí stav synchronizace mirroru docházky mezi Excelem a SQLite databází."""
    return _get("/sync/status")


@mcp.tool()
def spustit_synchronizaci() -> str:
    """Spustí synchronizaci mirroru docházky (Excel → SQLite). Vyžaduje přihlášení v aplikaci."""
    return _post("/sync/run")


if __name__ == "__main__":
    mcp.run()
