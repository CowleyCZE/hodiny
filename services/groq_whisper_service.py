"""Přepis hlasových příkazů přes Groq Whisper API.

Audio se odesílá přímo na OpenAI-kompatibilní endpoint Groqu
(``POST /openai/v1/audio/transcriptions``) pomocí standardní knihovny,
bez nové závislosti. API klíč se čte výhradně z prostředí
(``GROQ_API_KEY``) a nikdy se neloguje ani nevrací v chybových hláškách.

Ověřeno v oficiální dokumentaci Groqu 26. 12. 2026
(https://console.groq.com/docs/speech-to-text a .../docs/rate-limits):
modely ``whisper-large-v3-turbo`` a ``whisper-large-v3``, podporované
formáty flac/mp3/mp4/mpeg/mpga/m4a/ogg/wav/webm, max. 25 MB na free
tarifu; free limity 10 požadavků/min, 100/den, 1 800 audio sekund/hod
a 7 200 audio sekund/den na organizaci.
"""

import json
import os
import re
import urllib.error
import urllib.request
import uuid
from pathlib import Path

from utils.logger import setup_logger

logger = setup_logger("groq_whisper")

DEFAULT_API_BASE_URL = "https://api.groq.com/openai/v1"
DEFAULT_MODEL = "whisper-large-v3-turbo"
SUPPORTED_MODELS = {"whisper-large-v3-turbo", "whisper-large-v3"}
SUPPORTED_EXTENSIONS = {".flac", ".mp3", ".mp4", ".mpeg", ".mpga", ".m4a", ".ogg", ".wav", ".webm"}
# Strop free tarifu Groqu; lokální výchozí limit je nižší, hlasový příkaz je krátký.
FREE_TIER_MAX_BYTES = 25 * 1024 * 1024
DEFAULT_MAX_BYTES = 10 * 1024 * 1024
DEFAULT_PROMPT = (
    "Český hlasový příkaz pro evidenci pracovní doby. "
    "Časy zapisuj číslicemi, například od 7:00 do 16:00, oběd 0,5 hodiny."
)


class GroqWhisperNotConfigured(Exception):
    """Chybí GROQ_API_KEY – frontend má použít záložní rozpoznávání v prohlížeči."""


class GroqWhisperError(Exception):
    """Chyba volání Groq API; ``status_code`` je HTTP kód pro klienta aplikace."""

    def __init__(self, message, status_code=502, retry_after=None, code="groq_unavailable"):
        super().__init__(message)
        self.status_code = status_code
        self.retry_after = retry_after
        self.code = code


def _env_int(name, default, minimum, maximum):
    try:
        value = int(os.environ.get(name, "") or default)
    except ValueError:
        logger.warning("Neplatná hodnota %s, používám výchozí %s.", name, default)
        return default
    return max(minimum, min(value, maximum))


def max_audio_bytes():
    """Maximální velikost nahrávky v bajtech (env, strop 25 MB free tarifu)."""
    return _env_int("GROQ_WHISPER_MAX_BYTES", DEFAULT_MAX_BYTES, 1024, FREE_TIER_MAX_BYTES)


def _resolve_model(model):
    resolved = (model or os.environ.get("GROQ_WHISPER_MODEL") or DEFAULT_MODEL).strip()
    if resolved not in SUPPORTED_MODELS:
        logger.warning("Nepodporovaný Groq Whisper model %r, používám %s.", resolved, DEFAULT_MODEL)
        return DEFAULT_MODEL
    return resolved


def _resolve_language(language):
    resolved = (language or os.environ.get("GROQ_WHISPER_LANGUAGE") or "cs").strip().lower()
    if not re.fullmatch(r"[a-z]{2,3}", resolved):
        logger.warning("Neplatný jazyk přepisu %r, používám cs.", resolved)
        return "cs"
    return resolved


def _safe_filename(filename):
    name = Path(filename or "hlasovy-prikaz.webm").name
    name = re.sub(r"[^A-Za-z0-9._-]", "_", name) or "hlasovy-prikaz.webm"
    return name[:120]


def _build_multipart(fields, file_field, filename, content_type, audio_bytes):
    boundary = f"----hodiny-{uuid.uuid4().hex}"
    chunks = []
    for name, value in fields.items():
        chunks.append(
            f'--{boundary}\r\nContent-Disposition: form-data; name="{name}"\r\n\r\n{value}\r\n'.encode("utf-8")
        )
    chunks.append(
        (
            f'--{boundary}\r\nContent-Disposition: form-data; name="{file_field}"; '
            f'filename="{filename}"\r\nContent-Type: {content_type}\r\n\r\n'
        ).encode("utf-8")
    )
    chunks.append(audio_bytes)
    chunks.append(f"\r\n--{boundary}--\r\n".encode("utf-8"))
    return b"".join(chunks), boundary


def _sanitize(message, api_key):
    text = str(message or "").strip()
    if api_key:
        text = text.replace(api_key, "[redacted]")
    return text[:300]


def _upstream_error(error, api_key):
    """Převede HTTP chybu Groqu na bezpečnou chybu pro klienta (bez klíče)."""
    retry_after = None
    raw_retry = error.headers.get("retry-after") if error.headers else None
    if raw_retry:
        try:
            retry_after = max(0, int(float(raw_retry)))
        except ValueError:
            retry_after = None
    detail = ""
    try:
        payload = json.loads(error.read(8192).decode("utf-8", "replace"))
        detail = (payload.get("error") or {}).get("message", "")
    except (ValueError, AttributeError, OSError):
        detail = ""
    detail = _sanitize(detail, api_key)

    if error.code == 429:
        message = "Groq Whisper je dočasně vyčerpaný (limit free tarifu)."
        if retry_after is not None:
            message += f" Zkuste to znovu za {retry_after} s."
        return GroqWhisperError(message, status_code=429, retry_after=retry_after, code="rate_limited")
    if error.code in {401, 403}:
        return GroqWhisperError(
            "Groq odmítl API klíč. Zkontrolujte GROQ_API_KEY v prostředí serveru.",
            status_code=503,
            code="groq_not_configured",
        )
    if error.code == 413:
        return GroqWhisperError("Nahrávka je pro Groq Whisper příliš velká.", status_code=413, code="audio_too_large")
    if error.code == 400:
        return GroqWhisperError(
            f"Groq Whisper nahrávku odmítl. {detail}".strip(), status_code=400, code="audio_rejected"
        )
    return GroqWhisperError(
        f"Groq Whisper vrátil chybu {error.code}. {detail}".strip(), status_code=502, code="groq_unavailable"
    )


def transcribe_audio(audio_bytes, filename, content_type=None, *, api_key=None, model=None, language=None, opener=None):
    """Přepíše audio na text přes Groq Whisper a vrátí dict s textem a metadaty.

    Vyvolá ``ValueError`` pro neplatný vstup, ``GroqWhisperNotConfigured``
    bez API klíče a ``GroqWhisperError`` při chybě služby/limitu.
    """
    key = (api_key if api_key is not None else os.environ.get("GROQ_API_KEY") or "").strip()
    if not key:
        raise GroqWhisperNotConfigured("GROQ_API_KEY není nastaven.")
    if not audio_bytes:
        raise ValueError("Nahrávka je prázdná.")
    limit = max_audio_bytes()
    if len(audio_bytes) > limit:
        raise ValueError(f"Nahrávka je příliš velká (max. {limit // (1024 * 1024)} MB).")

    safe_name = _safe_filename(filename)
    extension = Path(safe_name).suffix.lower()
    if extension not in SUPPORTED_EXTENSIONS:
        raise ValueError("Nepodporovaný formát nahrávky. Podporované: " + ", ".join(sorted(SUPPORTED_EXTENSIONS)))

    resolved_model = _resolve_model(model)
    resolved_language = _resolve_language(language)
    prompt = (os.environ.get("GROQ_WHISPER_PROMPT") or DEFAULT_PROMPT).strip()[:1000]
    base_url = (os.environ.get("GROQ_API_BASE_URL") or DEFAULT_API_BASE_URL).strip().rstrip("/")
    timeout = _env_int("GROQ_WHISPER_TIMEOUT", 30, 5, 120)

    body, boundary = _build_multipart(
        {
            "model": resolved_model,
            "language": resolved_language,
            "response_format": "json",
            "temperature": "0",
            "prompt": prompt,
        },
        "file",
        safe_name,
        content_type or "application/octet-stream",
        audio_bytes,
    )
    request = urllib.request.Request(
        f"{base_url}/audio/transcriptions",
        data=body,
        method="POST",
        headers={
            "Authorization": f"Bearer {key}",
            "Content-Type": f"multipart/form-data; boundary={boundary}",
            "Accept": "application/json",
        },
    )
    open_url = opener or urllib.request.urlopen
    try:
        with open_url(request, timeout=timeout) as response:
            payload = json.loads(response.read().decode("utf-8"))
    except urllib.error.HTTPError as error:
        logger.warning("Groq Whisper HTTP %s (model %s, %s B).", error.code, resolved_model, len(audio_bytes))
        raise _upstream_error(error, key) from error
    except (urllib.error.URLError, TimeoutError, OSError) as error:
        logger.warning("Groq Whisper nedostupný: %s", _sanitize(error, key))
        raise GroqWhisperError("Groq Whisper je momentálně nedostupný.", status_code=502) from error
    except ValueError as error:
        raise GroqWhisperError("Groq Whisper vrátil neplatnou odpověď.", status_code=502) from error

    text = str(payload.get("text") or "").strip()
    if not text:
        raise GroqWhisperError(
            "V nahrávce se nepodařilo rozpoznat řeč. Zkuste to prosím znovu a mluvte zřetelně.",
            status_code=422,
            code="empty_transcript",
        )
    logger.info("Groq Whisper přepis hotový (model %s, %s B, %s znaků).", resolved_model, len(audio_bytes), len(text))
    return {"text": text, "model": resolved_model, "language": resolved_language, "provider": "groq_whisper"}
