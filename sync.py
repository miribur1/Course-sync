from __future__ import annotations

from datetime import datetime, timedelta, timezone
import html
import http.client
import io
import json
import logging
import os
import re
import time
from pathlib import Path
from typing import Callable
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from zoneinfo import ZoneInfo

import fitz  # PyMuPDF
import markdown
from dotenv import load_dotenv
from google import genai
from google.auth.transport.requests import Request
from google.genai import types
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload

load_dotenv()

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("course-sync")

SCOPES = ["https://www.googleapis.com/auth/drive"]
FOLDER_MIME = "application/vnd.google-apps.folder"
GDOC_MIME = "application/vnd.google-apps.document"
GSLIDES_MIME = "application/vnd.google-apps.presentation"
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
DOC_MIME = "application/msword"
WORD_MIMES = {DOCX_MIME, DOC_MIME}

OUTPUT_FOLDER_NAME = "_מוכן ל-NotebookLM"
STATE_FOLDER_NAME = "_state"
STATE_FILE_NAME = "state.json"
MAXSTUDY_PDF_PREFIX = "_מוכן ל-MaxStudy - "
STATUS_GIST_FILENAME = "status.json"

# שמירה על EXTRACTION_VERSION = 4 מונעת עיבוד מחדש ב-Gemini לקבצים שכבר במטמון;
# העלאת OUTPUT_SCHEMA_VERSION = 5 מרעננת רק את בניית ה-Doc וה-PDF (כולל ניקוי הערות שוליים)
EXTRACTION_VERSION = 6
OUTPUT_SCHEMA_VERSION = 7

PDF_CHUNK_PAGES = 2
SLIDES_CHUNK_PAGES = 3
HANDWRITING_CHUNK_PAGES = 2
GEMINI_SLEEP_SECONDS = float(os.getenv("GEMINI_SLEEP_SECONDS", "5"))
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "auto").strip() or "auto"
GEMINI_HANDWRITING_MODEL = os.getenv("GEMINI_HANDWRITING_MODEL", "auto").strip() or "auto"
ALLOWED_LATEST_MODELS = ("gemini-flash-latest", "gemini-pro-latest")
MODEL_COOLDOWN_SECONDS = 180
MIN_MODEL_VERSION = (2, 5)
RETRY_WAIT_SECONDS = (15, 30, 60, 90)
NETWORK_RETRY_WAIT_SECONDS = (5, 10, 20, 30)

IMAGE_MIMES = {
    "image/jpeg",
    "image/jpg",
    "image/png",
    "image/webp",
    "image/heic",
    "image/heif",
}

LOW_QUALITY_MODEL_TOKENS = (
    "lite",
    "nano",
    "8b",
)

EXCLUDED_MODEL_TOKENS = (
    *LOW_QUALITY_MODEL_TOKENS,
    "tts",
    "image",
    "live",
    "audio",
    "transcribe",
    "embedding",
    "robotics",
    "computer-use",
    "omni",
    "decision",
    "nano-banana",
    "customtools",
    "extended-thinking",
)

BIDI_CONTROLS_RE = re.compile(r"[\u200e\u200f\u202a-\u202e\u2066-\u2069]")

OCR_PDF_PROMPT = """אתה מומחה ל-OCR מדויק של מאמרים אקדמיים בעברית (ולעיתים מונחים וציטוטים באנגלית, צרפתית, גרמנית או לטינית), כולל סריקות מנוקדות (dithered) של כותר/מטח.
תמלל את כל הטקסט שבתמונות העמודים המצורפות מילה במילה, במדויק ובמלואו:
- אל תסכם, אל תקצר ואל תדלג על מילים, משפטים או פסקאות — גם בעמודים צפופים או מנוקדים.
- בסריקות מנוקדות או עם ניקוד צפוף, התמקד בזיהוי המילה העברית המלאה והמדויקת לפי ההקשר האקדמי (אל תיתן לנקודות סריקה או לניקוד לשבש אותיות כמו נ/ג או ו/י, ואל תמציא מילים משובשות).
- תמלל גם הערות קצרות בשוליים הצדדיים של העמוד בפורמט [שוליים: <טקסט ההערה>].
- תמלל במלואן את כל הערות השוליים שבתחתית העמוד ושמור על מספרי ההערות.
- אל תשתמש בפורמט LaTeX (כמו $^{12}$ או $^5$$^2$) או בסימן ^ להפניות להערות שוליים — כתוב מספרי הערות שוליים בסוגריים מרובעים בלבד, למשל [12].
- השמט כותרות עמוד רצות חוזרות (כמו שם כתב העת, שם המחבר/המאמר בראש כל עמוד, מספרי עמודים טכניים, כתובות URL של kotar.cet.ac.il ותאריכי הדפסה).
- השתמש בסוגריים לוגיים תקניים בלבד — פתיחה '(' לפני הטקסט וסגירה ')' אחריו (ללא היפוך חזותי).
- החזר Markdown נקי בלבד (ללא דברי פתיחה או סיום)."""

SLIDES_PDF_PROMPT = """אתה מומחה להמרת מצגות אקדמיות בעברית (ולעיתים באנגלית) לטקסט מובנה, מדויק ונאמן למקור.
מצורפות תמונות של שקופיות {start_page} עד {end_page} (מתוך {total_pages}), ולצד כל תמונה מצורף הטקסט הגולמי שחולץ משכבת ה-PDF כעוגן לאימות מילים.

פעל לפי הכללים הבאים בקפדנות:
- פתח כל שקופית בכותרת Markdown בפורמט: #### שקופית <מספר השקופית> — <כותרת השקופית>
- תמלל אך ורק את הטקסט שבאמת מופיע בשקופית (כולל טקסט בתוך איורים/מגילות/בועות). לעולם אל תמציא, אל תשלים ואל תוסיף רעיונות או נקודות שלא כתובים בשקופית!
- התעלם מסרגל הניווט הצדדי החוזר על עצמו בשקופיות (כגון רשימת פרקי המצגת החוזרת בשוליים), למעט בשקופית הפתיחה שבה מוצגים פרקי המצגת.
- המר טבלאות להשוואה לטבלאות Markdown תקניות.
- אם יש בשקופית איור, תרשים, דיאגרמה, ציר או סכמה שממחישים רעיון לימודי — תאר במדויק ובאופן קונקרטי אך ורק את מה שרואים בפועל תחת [תיאור איור/תרשים: ...]. אל תנחש אובייקטים שלא מופיעים בציור.
- השתמש בסוגריים לוגיים תקניים בלבד — פתיחה '(' לפני הטקסט וסגירה ')' אחריו.
- החזר Markdown נקי בלבד (ללא דברי פתיחה או סיום)."""

HANDWRITING_PROMPT = """אתה מומחה לפענוח סיכומי שיעור אקדמיים בכתב יד בעברית (בתחומי מדעי החברה והפילוסופיה).
תמלל במדויק את כל מה שכתוב בתמונות המצורפות לעברית מסודרת:
- שמור על הניסוח, הכותרות, הסעיפים, החיצים (← / → / ↓) והדגשים המקוריים של הכותבת.
- אל תסכם ואל תוסיף הסברים משלך.
- בדוק שכל מילה שפוענחה היא מילה תקנית והגיונית בהקשר האקדמי של המשפט — אל תייצר מילות ג'יבריש. אם מילה מסוימת אינה קריאה בוודאות, כתוב את ההשערה הסבירה ביותר והוסף לידה [?].
- השתמש בסוגריים לוגיים תקניים בלבד — פתיחה '(' לפני הטקסט וסגירה ')' אחריו.
- החזר Markdown נקי בלבד (ללא דברי פתיחה או סיום)."""


# ---------------------------------------------------------------------------
# Live Status Reporter (GitHub Gist)
# ---------------------------------------------------------------------------

def _now_israel() -> datetime:
    try:
        return datetime.now(ZoneInfo("Asia/Jerusalem"))
    except Exception:
        return datetime.now(timezone(timedelta(hours=2)))


class StatusReporter:
    """מדווח התקדמות חיה לקובץ status.json ב-GitHub Gist עבור ממשק ה-Web."""

    def __init__(self) -> None:
        self.gist_id = os.getenv("STATUS_GIST_ID", "").strip()
        self.token = os.getenv("STATUS_GIST_TOKEN", "").strip()
        self.enabled = bool(self.gist_id and self.token)
        now = _now_israel()
        self.data: dict = {
            "state": "idle",
            "stage": "",
            "course_name": "",
            "root_folder_id": "",
            "root_folder_url": "",
            "output_folder_url": "",
            "current_lecture": "",
            "current_file": "",
            "completed_lectures": 0,
            "total_lectures": 0,
            "updated_lectures": 0,
            "progress": 0,
            "message": "",
            "scan_only": False,
            "target_lecture": "",
            "force_mode": "none",
            "github_run_id": os.getenv("GITHUB_RUN_ID", "").strip(),
            "available_lectures": [],
            "fallback_used": False,
            "fallback_files": [],
            "started_at": now.isoformat(timespec="seconds"),
            "updated_at": now.isoformat(timespec="seconds"),
            "updated_time_display": now.strftime("%H:%M"),
        }
        if not self.enabled:
            log.info("דיווח התקדמות חי ל-Gist כבוי (לא הוגדרו STATUS_GIST_ID / STATUS_GIST_TOKEN).")

    def update(self, **kwargs) -> None:
        now = _now_israel()
        self.data.update(kwargs)
        self.data["updated_at"] = now.isoformat(timespec="seconds")
        self.data["updated_time_display"] = now.strftime("%H:%M")

        if not self.enabled:
            return

        payload = json.dumps(
            {
                "files": {
                    STATUS_GIST_FILENAME: {
                        "content": json.dumps(self.data, ensure_ascii=False, indent=2)
                    }
                }
            },
            ensure_ascii=False,
        ).encode("utf-8")

        req = urllib.request.Request(
            url=f"https://api.github.com/gists/{self.gist_id}",
            data=payload,
            method="PATCH",
            headers={
                "Authorization": f"Bearer {self.token}",
                "Accept": "application/vnd.github+json",
                "Content-Type": "application/json; charset=utf-8",
                "User-Agent": "Course-OCR-sync",
            },
        )
        try:
            with urllib.request.urlopen(req, timeout=10):
                pass
        except Exception as e:
            log.warning("עדכון סטטוס ב-Gist נכשל (הסנכרון ממשיך כרגיל): %s", e)


# ---------------------------------------------------------------------------
# Gemini dynamic model discovery & strict quality-only runner
# ---------------------------------------------------------------------------

def _strip_models_prefix(name: str) -> str:
    return name[7:] if name.startswith("models/") else name


def _is_blocked_low_quality_model(model_name: str) -> bool:
    lower = _strip_models_prefix(model_name).lower()
    return any(tok in lower for tok in LOW_QUALITY_MODEL_TOKENS)


def _parse_gemini_version(model_name: str) -> tuple[str, int, int, int, int] | None:
    """מחזיר (tier, major, minor, is_stable, rev) אך ורק עבור מודלי flash / pro מלאים ואיכותיים (ללא lite)."""
    if _is_blocked_low_quality_model(model_name):
        return None
    m = re.match(
        r"^gemini-(\d+)(?:\.(\d+))?-(flash|pro)(?:-(preview|exp)(?:-[\d-]+)?|-(\d{3}))?$",
        model_name,
    )
    if not m:
        return None
    major = int(m.group(1))
    minor = int(m.group(2) or 0)
    if (major, minor) < MIN_MODEL_VERSION:
        return None
    family = m.group(3)
    is_stable = 0 if m.group(4) else 1
    rev = int(m.group(5) or 0)
    return (family, major, minor, is_stable, rev)


def list_available_text_models(client: genai.Client) -> list[str]:
    available: list[str] = []
    try:
        for m in client.models.list():
            raw_name = getattr(m, "name", "") or ""
            short = _strip_models_prefix(raw_name)
            short_lower = short.lower()
            if not short_lower.startswith("gemini-"):
                continue
            if any(tok in short_lower for tok in EXCLUDED_MODEL_TOKENS):
                continue
            actions = getattr(m, "supported_actions", None)
            if actions is not None and "generateContent" not in actions:
                continue
            available.append(short)
    except Exception as e:
        log.warning("לא ניתן היה לשלוף את רשימת המודלים מה-API (%s); משתמש בגיבוי איכותי בלבד.", e)
        available = ["gemini-2.5-flash", "gemini-2.5-pro", "gemini-flash-latest", "gemini-pro-latest"]
    return available


def _is_quality_model(model_name: str) -> bool:
    """מאשר רק מודלי Flash/Pro איכותיים מגרסה 2.5 ומעלה או כינויי latest תואמים (וחוסם לחלוטין lite/nano/8b)."""
    clean = _strip_models_prefix(model_name).strip()
    if not clean or _is_blocked_low_quality_model(clean):
        return False
    lower = clean.lower()
    if any(tok in lower for tok in EXCLUDED_MODEL_TOKENS):
        return False
    return clean in ALLOWED_LATEST_MODELS or _parse_gemini_version(clean) is not None


def rank_candidate_models(
    available: list[str],
    preferred: str = "auto",
    allow_pro: bool = False,
) -> list[str]:
    """
    מדרג מודלי Gemini איכותיים בלבד (גרסה 2.5+ או latest, ללא lite/nano/8b):
    - במצב כללי (allow_pro=False): מתחיל מ-Flash ממוספר יציב, עובר ל-flash-latest / Flash preview,
      ורק בגיבוי עובר למודלי Pro איכותיים.
    - במצב כתב יד (allow_pro=True): מתחיל מ-Pro ממוספר יציב, עובר ל-pro-latest / Pro preview,
      ורק בגיבוי עובר למודלי Flash איכותיים.
    """
    avail_set = {_strip_models_prefix(m).strip() for m in available if _is_quality_model(m)}
    ranked: list[str] = []

    def add_unique(name: str) -> None:
        clean = _strip_models_prefix(name).strip()
        if clean and _is_quality_model(clean) and clean not in ranked:
            ranked.append(clean)

    if preferred and preferred.lower() != "auto":
        clean_pref = _strip_models_prefix(preferred).strip()
        if _is_blocked_low_quality_model(clean_pref):
            raise ValueError(
                f"המודל {clean_pref} חסום — אין להשתמש במודלי lite/nano/8b."
            )
        if not _is_quality_model(clean_pref):
            raise ValueError(
                f"המודל {clean_pref} אינו מאושר — מותרים רק מודלי Flash/Pro איכותיים מגרסה 2.5 ומעלה."
            )
        add_unique(clean_pref)

    parsed_models: list[tuple[str, tuple[str, int, int, int, int]]] = []
    for m in avail_set:
        parsed = _parse_gemini_version(m)
        if parsed is not None:
            parsed_models.append((m, parsed))

    def _sorted_group(family: str, is_stable: int) -> list[str]:
        group = [
            (m, p)
            for m, p in parsed_models
            if p[0] == family and p[3] == is_stable
        ]
        # מיון לפי גרסה יורדת (major, minor, rev)
        group.sort(key=lambda item: (item[1][1], item[1][2], item[1][4], item[0]), reverse=True)
        return [m for m, _ in group]

    stable_flash = _sorted_group("flash", 1)
    preview_flash = _sorted_group("flash", 0)
    stable_pro = _sorted_group("pro", 1)
    preview_pro = _sorted_group("pro", 0)

    flash_chain = (
        stable_flash
        + (["gemini-flash-latest"] if "gemini-flash-latest" in avail_set else [])
        + preview_flash
    )
    pro_chain = (
        stable_pro
        + (["gemini-pro-latest"] if "gemini-pro-latest" in avail_set else [])
        + preview_pro
    )

    ordered_chains = (pro_chain + flash_chain) if allow_pro else (flash_chain + pro_chain)
    for model_name in ordered_chains:
        add_unique(model_name)

    if not ranked:
        defaults = (
            ["gemini-2.5-pro", "gemini-pro-latest", "gemini-2.5-flash", "gemini-flash-latest"]
            if allow_pro
            else ["gemini-2.5-flash", "gemini-flash-latest", "gemini-2.5-pro", "gemini-pro-latest"]
        )
        for model_name in defaults:
            add_unique(model_name)

    return ranked


def _extract_response_text(response) -> str:
    candidates = getattr(response, "candidates", None) or []
    if candidates and getattr(candidates[0], "content", None):
        parts = getattr(candidates[0].content, "parts", None) or []
        texts = [
            p.text
            for p in parts
            if getattr(p, "text", None) and not getattr(p, "thought", False)
        ]
        if texts:
            return "".join(texts).strip()
    return (getattr(response, "text", None) or "").strip()


TRANSIENT_NETWORK_EXC_NAMES = (
    "remoteprotocolerror",
    "localprotocolerror",
    "protocolerror",
    "readerror",
    "writeerror",
    "connecterror",
    "connecttimeout",
    "readtimeout",
    "writetimeout",
    "pooltimeout",
    "timeoutexception",
    "networkerror",
    "proxyerror",
    "closeerror",
    "incompleteread",
    "sslerror",
)

TRANSIENT_NETWORK_MSG_TOKENS = (
    "server disconnected",
    "without sending a response",
    "peer closed connection",
    "connection closed",
    "broken pipe",
    "connection reset",
    "connection aborted",
    "reset by peer",
    "unexpected eof",
    "eof occurred",
    "stream reset",
    "timed out",
    "read timeout",
    "connect timeout",
    "incomplete chunked read",
    "remoteprotocolerror",
)


def _iter_exception_chain(exc: BaseException):
    seen: set[int] = set()
    curr: BaseException | None = exc
    while curr is not None and id(curr) not in seen:
        seen.add(id(curr))
        yield curr
        curr = curr.__cause__ or curr.__context__


def _is_transient_network_error(exc: BaseException) -> bool:
    """מזהה ניתוקי רשת/פרוטוקול זמניים (כולל httpx / httpx2 / httpcore RemoteProtocolError) לפי סוג השגיאה והודעתה."""
    for err in _iter_exception_chain(exc):
        if isinstance(
            err,
            (BrokenPipeError, ConnectionError, TimeoutError, http.client.HTTPException),
        ):
            return True
        cls_name = type(err).__name__.lower()
        if any(tok in cls_name for tok in TRANSIENT_NETWORK_EXC_NAMES):
            return True
        err_msg_lower = str(err).lower()
        if any(tok in err_msg_lower for tok in TRANSIENT_NETWORK_MSG_TOKENS):
            return True
    return False


class GeminiRunner:
    def __init__(
        self,
        client: genai.Client,
        candidates: list[str],
        label: str = "כללי",
        status_callback: Callable[[str], None] | None = None,
    ):
        self.client = client
        self.candidates = [m for m in candidates if _is_quality_model(m)]
        if not self.candidates:
            raise RuntimeError(f"לא נמצאו מודלי Gemini איכותיים זמינים ({label}).")
        self.label = label
        self.status_callback = status_callback
        self.disabled_models: set[str] = set()
        self.model_cooldown_until: dict[str, float] = {}
        self.thinking_budget_supported: dict[str, bool] = {}
        self.file_models_used: list[str] = []
        self.file_used_fallback: bool = False
        self._showing_wait_msg: bool = False
        backups = ", ".join(self.candidates[1:6]) or "אין (עוצר בשגיאה בעומס)"
        log.info("מודל Gemini (%s): %s (גיבויים איכותיים: %s)", label, self.candidates[0], backups)

    def reset_file_tracking(self) -> None:
        self.file_models_used = []
        self.file_used_fallback = False

    def _record_model_use(self, model_name: str) -> None:
        if model_name not in self.file_models_used:
            self.file_models_used.append(model_name)
        if model_name != self.candidates[0]:
            self.file_used_fallback = True

    def _notify_wait(self, text: str) -> None:
        if self.status_callback:
            self._showing_wait_msg = bool(text)
            self.status_callback(text)

    def _build_config(self, model_name: str, disable_thinking: bool) -> types.GenerateContentConfig:
        if disable_thinking and self.thinking_budget_supported.get(model_name, True):
            try:
                return types.GenerateContentConfig(
                    temperature=0.0,
                    thinking_config=types.ThinkingConfig(thinking_budget=0),
                )
            except Exception:
                self.thinking_budget_supported[model_name] = False
        return types.GenerateContentConfig(temperature=0.0)

    def generate(
        self,
        contents: list,
        max_retries: int = 5,
        disable_thinking: bool = False,
    ) -> str:
        now = time.monotonic()
        non_disabled = [
            m
            for m in self.candidates
            if m not in self.disabled_models and not _is_blocked_low_quality_model(m)
        ]
        ready = [m for m in non_disabled if self.model_cooldown_until.get(m, 0.0) <= now]
        ordered_to_try = ready + [m for m in non_disabled if m not in ready]

        last_error: Exception | None = None
        last_transient_error: Exception | None = None

        for idx, model_name in enumerate(ordered_to_try):
            if _is_blocked_low_quality_model(model_name):
                continue

            attempt = 0
            while attempt < max_retries:
                attempt += 1
                try:
                    response = self.client.models.generate_content(
                        model=model_name,
                        contents=contents,
                        config=self._build_config(model_name, disable_thinking),
                    )
                    self.model_cooldown_until.pop(model_name, None)
                    if self._showing_wait_msg:
                        self._notify_wait("")
                    self._record_model_use(model_name)
                    if model_name != self.candidates[0]:
                        log.info("  [גיבוי איכותי %s] מנה עובדה בהצלחה באמצעות %s", self.label, model_name)
                    time.sleep(GEMINI_SLEEP_SECONDS)
                    return _extract_response_text(response)
                except Exception as e:
                    last_error = e
                    msg = str(e)
                    msg_lower = msg.lower()

                    if (
                        disable_thinking
                        and self.thinking_budget_supported.get(model_name, True)
                        and any(k in msg_lower for k in ("thinking", "budget", "invalid_argument"))
                    ):
                        log.info(
                            "המודל %s אינו תומך ב-thinking_budget=0; ממשיך במצב רגיל.",
                            model_name,
                        )
                        self.thinking_budget_supported[model_name] = False
                        attempt -= 1
                        continue

                    is_daily_quota_exhausted = (
                        any(k in msg for k in ("429", "RESOURCE_EXHAUSTED"))
                        and any(k in msg_lower for k in ("perday", "requestsperday", "per_day"))
                    )
                    is_model_unavailable = is_daily_quota_exhausted or any(
                        k in msg
                        for k in (
                            "404",
                            "NOT_FOUND",
                            "403",
                            "PERMISSION_DENIED",
                            "no longer available",
                            "limit: 0",
                        )
                    )
                    if is_model_unavailable:
                        self.disabled_models.add(model_name)
                        if idx + 1 < len(ordered_to_try):
                            next_model = ordered_to_try[idx + 1]
                            log.warning(
                                "המודל %s אינו זמין — עובר אוטומטית למודל האיכותי הבא: %s",
                                model_name,
                                next_model,
                            )
                            break
                        if last_transient_error is not None:
                            raise RuntimeError(
                                f"כל המודלים האיכותיים של Gemini ({self.label}) עמוסים כרגע — "
                                f"הריצה נעצרה כדי לא להתפשר על איכות הפענוח. נסי שוב מאוחר יותר. ({last_transient_error})"
                            ) from last_transient_error
                        raise

                    is_network_err = _is_transient_network_error(e)
                    is_transient = (
                        is_network_err
                        or any(
                            k in msg
                            for k in ("429", "RESOURCE_EXHAUSTED", "503", "500", "504", "UNAVAILABLE")
                        )
                        or any(
                            k in msg_lower
                            for k in (
                                "high demand",
                                "overloaded",
                            )
                        )
                    )

                    if is_transient:
                        last_transient_error = e
                        if attempt < max_retries:
                            wait_table = NETWORK_RETRY_WAIT_SECONDS if is_network_err else RETRY_WAIT_SECONDS
                            wait = wait_table[min(attempt - 1, len(wait_table) - 1)]
                            if is_network_err:
                                log.warning(
                                    "ניתוק רשת זמני מול %s (%s: %s) — ניסיון %d/%d. ממתין %d שניות...",
                                    model_name,
                                    type(e).__name__,
                                    msg,
                                    attempt,
                                    max_retries,
                                    wait,
                                )
                                self._notify_wait(f"ניתוק רשת זמני מול Gemini, מנסה שוב בעוד {wait} שניות...")
                            else:
                                log.warning(
                                    "עומס / מגבלת קצב ב-%s (ניסיון %d/%d). ממתין %d שניות...",
                                    model_name,
                                    attempt,
                                    max_retries,
                                    wait,
                                )
                                self._notify_wait(f"ממתינה {wait} שניות לעומס זמני ב-Gemini...")
                            time.sleep(wait)
                            continue

                        self.model_cooldown_until[model_name] = time.monotonic() + MODEL_COOLDOWN_SECONDS
                        if idx + 1 < len(ordered_to_try):
                            next_model = ordered_to_try[idx + 1]
                            log.warning(
                                "המודל %s עמוס גם אחרי %d ניסיונות — עובר זמנית למודל איכותי חלופי: %s (צינון %d שניות)",
                                model_name,
                                max_retries,
                                next_model,
                                MODEL_COOLDOWN_SECONDS,
                            )
                            self._notify_wait(
                                f"עומס ב-{model_name}, מנסה מודל איכותי חלופי ({next_model})..."
                            )
                            break

                        raise RuntimeError(
                            f"כל המודלים האיכותיים של Gemini ({self.label}) עמוסים כרגע — "
                            f"הריצה נעצרה כדי לא להתפשר על איכות הפענוח. נסי שוב מאוחר יותר. ({e})"
                        ) from e

                    raise

        if last_transient_error is not None:
            raise RuntimeError(
                f"כל המודלים האיכותיים של Gemini ({self.label}) עמוסים כרגע — "
                f"הריצה נעצרה כדי לא להתפשר על איכות הפענוח. נסי שוב מאוחר יותר. ({last_transient_error})"
            ) from last_transient_error
        if last_error is not None:
            raise last_error
        raise RuntimeError(f"כל המודלים האיכותיים של Gemini ({self.label}) נכשלו.")


# ---------------------------------------------------------------------------
# Google Drive helpers
# ---------------------------------------------------------------------------

def escape_drive_query(value: str) -> str:
    return value.replace("\\", "\\\\").replace("'", "\\'")


def extract_drive_folder_id(raw_value: str) -> str:
    """מחלץ מזהה תיקיית Google Drive מתוך מזהה גולמי או קישור מלא (כולל קישורי מובייל)."""
    val = (raw_value or "").strip()
    if not val:
        raise ValueError("חסר מזהה או קישור לתיקיית הקורס ב-Google Drive (DRIVE_ROOT_FOLDER_ID).")

    if re.search(
        r"drive\.google\.com/(?:file|document|presentation|spreadsheets)/d/|docs\.google\.com/",
        val,
    ):
        raise ValueError(
            "נראה שהודבק קישור לקובץ ולא לתיקייה ב-Google Drive. יש להדביק קישור לתיקיית הקורס."
        )

    m = re.search(r"/folders/([a-zA-Z0-9_-]{10,})", val)
    if m:
        return m.group(1)

    m = re.search(r"[?&]id=([a-zA-Z0-9_-]{10,})", val)
    if m:
        return m.group(1)

    if re.fullmatch(r"[a-zA-Z0-9_-]{10,}", val):
        return val

    raise ValueError(
        "הקישור או מזהה התיקייה שהוזנו אינם תקינים. יש להעתיק קישור לתיקייה מ-Google Drive."
    )


def _reset_drive_connections(service) -> None:
    """סוגר ומנקה חיבורי keep-alive ישנים/מנותקים בתוך httplib2 (כולל מעטפת AuthorizedHttp)."""
    seen: set[int] = set()
    curr = getattr(service, "_http", None)
    while curr is not None and id(curr) not in seen:
        seen.add(id(curr))
        conns = getattr(curr, "connections", None)
        if isinstance(conns, dict):
            for conn in list(conns.values()):
                try:
                    conn.close()
                except Exception:
                    pass
            conns.clear()
        curr = getattr(curr, "http", None)


def _drive_call_with_retry(service, fn: Callable, action_name: str, max_attempts: int = 4):
    """מריץ פעולת Google Drive עם איפוס חיבור אוטומטי וניסיון חוזר במקרה של Broken pipe או שגיאת רשת זמנית."""
    for attempt in range(1, max_attempts + 1):
        try:
            return fn()
        except HttpError as e:
            status = getattr(e.resp, "status", None)
            if status in (429, 500, 502, 503, 504) and attempt < max_attempts:
                wait = 2 * attempt
                log.warning(
                    "שגיאה זמנית מ-Google Drive (%s) בזמן %s — מאפס חיבור ומנסה שוב (%d/%d) בעוד %d שניות...",
                    status,
                    action_name,
                    attempt,
                    max_attempts,
                    wait,
                )
                _reset_drive_connections(service)
                time.sleep(wait)
                continue
            raise
        except (
            BrokenPipeError,
            ConnectionError,
            TimeoutError,
            http.client.HTTPException,
            OSError,
        ) as e:
            if attempt >= max_attempts:
                raise
            wait = 2 * attempt
            log.warning(
                "חיבור Google Drive נותק בזמן %s (%s) — מאפס חיבור ומנסה שוב (%d/%d) בעוד %d שניות...",
                action_name,
                e,
                attempt,
                max_attempts,
                wait,
            )
            _reset_drive_connections(service)
            time.sleep(wait)


def verify_root_folder(service, root_folder_id: str) -> str:
    """מאמת שהתיקייה הראשית נגישה ובעלת הרשאת עריכה, ומחזיר את שם הקורס."""
    try:
        meta = _drive_call_with_retry(
            service,
            lambda: service.files()
            .get(
                fileId=root_folder_id,
                fields="id, name, mimeType, trashed, capabilities(canAddChildren, canEdit)",
                supportsAllDrives=True,
            )
            .execute(),
            "אימות תיקיית הקורס",
        )
    except HttpError as e:
        status = getattr(e.resp, "status", None)
        if status in (403, 404):
            raise PermissionError(
                "לא ניתן לגשת לתיקיית הקורס בדרייב. ודאי שהקישור נכון ושהתיקייה משותפת בהרשאת עריכה (Editor)."
            ) from e
        raise

    if meta.get("trashed"):
        raise ValueError(f"התיקייה '{meta.get('name', '')}' נמצאת באשפה ב-Google Drive.")

    if meta.get("mimeType") != FOLDER_MIME:
        raise ValueError("הקישור שהוזן מצביע על קובץ ולא על תיקייה ב-Google Drive.")

    caps = meta.get("capabilities") or {}
    if caps.get("canAddChildren") is False:
        raise PermissionError(
            f"אין הרשאת עריכה בתיקייה '{meta.get('name', '')}'. יש לשתף אותה בהרשאת עריכה (Editor)."
        )

    return (meta.get("name") or "הקורס שלי").strip()


def get_drive_service():
    token_env = os.getenv("GOOGLE_TOKEN_JSON")
    token_path = Path("config/token.json")

    if token_env:
        token_info = json.loads(token_env)
    elif token_path.exists():
        token_info = json.loads(token_path.read_text(encoding="utf-8"))
    else:
        raise FileNotFoundError(
            "לא נמצאו אישורי Drive (לא GOOGLE_TOKEN_JSON ולא config/token.json)."
        )

    creds = Credentials.from_authorized_user_info(token_info, SCOPES)
    if creds.expired and creds.refresh_token:
        creds.refresh(Request())
        if not token_env and token_path.exists():
            token_path.write_text(creds.to_json(), encoding="utf-8")

    return build("drive", "v3", credentials=creds, cache_discovery=False)


def list_children(service, folder_id: str, only_folders: bool = False):
    q = f"'{folder_id}' in parents and trashed = false"
    if only_folders:
        q += f" and mimeType = '{FOLDER_MIME}'"
    items = []
    page_token = None
    while True:
        resp = _drive_call_with_retry(
            service,
            lambda pt=page_token: service.files()
            .list(
                q=q,
                fields="nextPageToken, files(id, name, mimeType, md5Checksum, modifiedTime)",
                pageSize=100,
                pageToken=pt,
                supportsAllDrives=True,
                includeItemsFromAllDrives=True,
            )
            .execute(),
            "קריאת תוכן תיקייה",
        )
        items.extend(resp.get("files", []))
        page_token = resp.get("nextPageToken")
        if not page_token:
            break
    return items


def list_lecture_files_recursive(
    service,
    folder_id: str,
    excluded_ids: set[str] | None = None,
    prefix: str = "",
    seen_ids: set[str] | None = None,
):
    """מחזיר את קובצי המקור בתיקיית הרצאה, תוך החרגת קבצי '_' / תוצרי פלט / סיכומי MaxStudy."""
    results = []
    for item in list_children(service, folder_id):
        if seen_ids is not None and not prefix:
            seen_ids.add(item["id"])
        name = item["name"]
        if (
            name.startswith("_")
            or name.startswith(MAXSTUDY_PDF_PREFIX)
            or (excluded_ids and item["id"] in excluded_ids)
        ):
            continue
        if item["mimeType"] == FOLDER_MIME:
            sub_prefix = f"{prefix}{name} / "
            results.extend(
                list_lecture_files_recursive(service, item["id"], excluded_ids, sub_prefix)
            )
        else:
            display_path = f"{prefix}{name}"
            if is_maxstudy_summary(display_path):
                log.info("  מדלג על סיכום MaxStudy (מוחרג משני הפלטים): %s", display_path)
                continue
            item["display_path"] = display_path
            results.append(item)
    return sorted(results, key=lambda x: natural_sort_key(x["display_path"]))


def is_supported_file(file_meta: dict) -> bool:
    mime = file_meta["mimeType"]
    name_lower = file_meta["display_path"].lower()
    return (
        mime in ("application/pdf", GSLIDES_MIME, GDOC_MIME, "text/plain")
        or mime in WORD_MIMES
        or mime in IMAGE_MIMES
        or name_lower.endswith((".txt", ".md", ".docx", ".doc"))
    )


def inspect_lecture_sync_status(
    service,
    folder: dict,
    state: dict,
    active_output_ids: set[str] | None = None,
    active_state_ids: set[str] | None = None,
) -> tuple[dict, list[dict], set[str]]:
    """בודק במהירות אילו קבצים קיימים בהרצאה והאם היא ממתינה לעדכון (כולל וידוא שקובצי הפלט לא נמחקו/באשפה)."""
    folder_id = folder["id"]
    folder_name = folder["name"]
    doc_title = format_doc_title(folder_name)
    folder_state = state["folders"].get(folder_id) or {}

    excluded_ids = set()
    if folder_state.get("maxstudy_pdf_id"):
        excluded_ids.add(folder_state["maxstudy_pdf_id"])

    seen_ids: set[str] = set()
    current_files = list_lecture_files_recursive(
        service, folder_id, excluded_ids=excluded_ids, seen_ids=seen_ids
    )
    supported_files = [f for f in current_files if is_supported_file(f)]
    current_ids = {f["id"] for f in current_files}
    cached_files = folder_state.get("files") or {}

    doc_id = folder_state.get("doc_id")
    doc_active = bool(doc_id and (active_output_ids is None or doc_id in active_output_ids))
    ms_pdf_id = folder_state.get("maxstudy_pdf_id")
    ms_active = bool(ms_pdf_id and ms_pdf_id in seen_ids)

    if not supported_files:
        needs_sync = False
    else:
        folder_changed = (
            folder_state.get("output_schema_version") != OUTPUT_SCHEMA_VERSION
            or any(old_id not in current_ids for old_id in cached_files)
        )
        if not folder_changed:
            for f in supported_files:
                fid = f["id"]
                sig = f.get("md5Checksum") or f.get("modifiedTime")
                prev = cached_files.get(fid)
                category = classify_file(f["display_path"], f["mimeType"])
                from_maxstudy = is_maxstudy_source(f["display_path"])
                cache_id = prev.get("cache_file_id") if prev else None
                cache_active = bool(
                    cache_id and (active_state_ids is None or cache_id in active_state_ids)
                )
                if not (
                    prev
                    and prev.get("signature") == sig
                    and cache_active
                    and prev.get("category") == category
                    and prev.get("is_maxstudy") == from_maxstudy
                    and prev.get("extraction_version") == EXTRACTION_VERSION
                ):
                    folder_changed = True
                    break

        has_non_maxstudy = any(
            not is_maxstudy_source(f["display_path"]) for f in supported_files
        )
        needs_nlm = folder_changed or not doc_active
        needs_maxstudy = has_non_maxstudy and (folder_changed or not ms_active)
        needs_sync = needs_nlm or needs_maxstudy

    info = {
        "id": folder_id,
        "name": folder_name,
        "doc_title": doc_title,
        "file_count": len(supported_files),
        "needs_sync": needs_sync,
        "synced": bool(supported_files and not needs_sync and doc_active),
    }
    return info, current_files, seen_ids


def get_or_create_folder(service, parent_id: str, name: str) -> str:
    safe_name = escape_drive_query(name)
    q = (
        f"'{parent_id}' in parents and name = '{safe_name}' "
        f"and mimeType = '{FOLDER_MIME}' and trashed = false"
    )

    def _run() -> str:
        resp = (
            service.files()
            .list(
                q=q,
                fields="files(id, name)",
                supportsAllDrives=True,
                includeItemsFromAllDrives=True,
            )
            .execute()
        )
        files = resp.get("files", [])
        if files:
            return files[0]["id"]

        created = (
            service.files()
            .create(
                body={"name": name, "mimeType": FOLDER_MIME, "parents": [parent_id]},
                fields="id",
                supportsAllDrives=True,
            )
            .execute()
        )
        log.info("נוצרה תיקייה חדשה בדרייב: %s", name)
        return created["id"]

    return _drive_call_with_retry(service, _run, f"איתור/יצירת תיקייה {name}")


def download_bytes(service, file_id: str) -> bytes:
    def _run() -> bytes:
        request = service.files().get_media(fileId=file_id, supportsAllDrives=True)
        buf = io.BytesIO()
        downloader = MediaIoBaseDownload(buf, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()
        return buf.getvalue()

    return _drive_call_with_retry(service, _run, "הורדת קובץ מ-Drive")


def export_bytes(service, file_id: str, mime_type: str) -> bytes:
    def _run() -> bytes:
        request = service.files().export_media(fileId=file_id, mimeType=mime_type)
        buf = io.BytesIO()
        downloader = MediaIoBaseDownload(buf, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()
        return buf.getvalue()

    return _drive_call_with_retry(service, _run, f"ייצוא קובץ מ-Drive ({mime_type})")


def upsert_bytes_file(
    service,
    parent_id: str,
    name: str,
    data: bytes,
    mimetype: str,
    file_id: str | None = None,
) -> str:
    def _run() -> str:
        if file_id:
            try:
                media = MediaIoBaseUpload(io.BytesIO(data), mimetype=mimetype, resumable=True)
                service.files().update(
                    fileId=file_id,
                    body={"name": name},
                    media_body=media,
                    supportsAllDrives=True,
                ).execute()
                return file_id
            except HttpError as e:
                if e.resp.status != 404:
                    raise

        safe_name = escape_drive_query(name)
        q = f"'{parent_id}' in parents and name = '{safe_name}' and trashed = false"
        existing = (
            service.files()
            .list(q=q, fields="files(id)", supportsAllDrives=True, includeItemsFromAllDrives=True)
            .execute()
            .get("files", [])
        )
        media = MediaIoBaseUpload(io.BytesIO(data), mimetype=mimetype, resumable=True)
        if existing:
            existing_id = existing[0]["id"]
            service.files().update(
                fileId=existing_id,
                body={"name": name},
                media_body=media,
                supportsAllDrives=True,
            ).execute()
            return existing_id

        created = (
            service.files()
            .create(
                body={"name": name, "parents": [parent_id]},
                media_body=media,
                fields="id",
                supportsAllDrives=True,
            )
            .execute()
        )
        return created["id"]

    return _drive_call_with_retry(service, _run, f"שמירת הקובץ {name}")


def upsert_text_file(
    service, parent_id: str, name: str, content: str, file_id: str | None = None
) -> str:
    return upsert_bytes_file(
        service, parent_id, name, content.encode("utf-8"), "text/plain", file_id
    )


def upsert_google_doc_from_html(
    service,
    output_folder_id: str,
    doc_title: str,
    html_content: str,
    existing_doc_id: str | None = None,
) -> str:
    html_bytes = html_content.encode("utf-8")

    def _run() -> str:
        if existing_doc_id:
            try:
                media = MediaIoBaseUpload(
                    io.BytesIO(html_bytes),
                    mimetype="text/html",
                    resumable=True,
                )
                service.files().update(
                    fileId=existing_doc_id,
                    body={"name": doc_title},
                    media_body=media,
                    fields="id",
                    supportsAllDrives=True,
                ).execute()
                return existing_doc_id
            except HttpError as e:
                if e.resp.status != 404:
                    raise
                log.warning("המסמך הקודם נמחק ידנית, יוצר מסמך חדש: %s", doc_title)

        media = MediaIoBaseUpload(
            io.BytesIO(html_bytes),
            mimetype="text/html",
            resumable=True,
        )
        created = (
            service.files()
            .create(
                body={
                    "name": doc_title,
                    "parents": [output_folder_id],
                    "mimeType": GDOC_MIME,
                },
                media_body=media,
                fields="id",
                supportsAllDrives=True,
            )
            .execute()
        )
        return created["id"]

    return _drive_call_with_retry(service, _run, f"עדכון Google Doc ({doc_title})")


def html_to_selectable_pdf_via_drive(
    service, state_folder_id: str, html_content: str
) -> bytes:
    """ממיר HTML בעברית (RTL) ל-PDF עם טקסט Selectable דרך מנוע ההמרה של Google Docs."""
    html_bytes = html_content.encode("utf-8")

    def _create_temp() -> str:
        media = MediaIoBaseUpload(
            io.BytesIO(html_bytes),
            mimetype="text/html",
            resumable=True,
        )
        temp_doc = (
            service.files()
            .create(
                body={
                    "name": "_temp_pdf_render",
                    "parents": [state_folder_id],
                    "mimeType": GDOC_MIME,
                },
                media_body=media,
                fields="id",
                supportsAllDrives=True,
            )
            .execute()
        )
        return temp_doc["id"]

    temp_id = _drive_call_with_retry(service, _create_temp, "יצירת מסמך זמני להמרת PDF")
    try:
        return export_bytes(service, temp_id, "application/pdf")
    finally:
        try:
            _drive_call_with_retry(
                service,
                lambda: service.files().delete(fileId=temp_id, supportsAllDrives=True).execute(),
                "מחיקת מסמך זמני",
                max_attempts=2,
            )
        except Exception:
            log.warning("לא ניתן היה למחוק את קובץ ההמרה הזמני (%s).", temp_id)


def convert_word_file_to_text_via_drive(
    service, file_id: str, state_folder_id: str | None, file_name: str
) -> str:
    """ממיר קובץ Word ישן (.doc) או קובץ Word שאינו ZIP תקני דרך Google Docs זמני ומייצא טקסט."""
    body: dict = {"name": "_temp_word_convert", "mimeType": GDOC_MIME}
    if state_folder_id:
        body["parents"] = [state_folder_id]

    temp_doc = _drive_call_with_retry(
        service,
        lambda: service.files()
        .copy(
            fileId=file_id,
            body=body,
            fields="id",
            supportsAllDrives=True,
        )
        .execute(),
        f"המרת קובץ Word זמנית ({file_name})",
    )
    temp_id = temp_doc["id"]
    try:
        return export_bytes(service, temp_id, "text/plain").decode("utf-8", errors="replace")
    finally:
        try:
            _drive_call_with_retry(
                service,
                lambda: service.files().delete(fileId=temp_id, supportsAllDrives=True).execute(),
                "מחיקת קובץ המרת Word זמני",
                max_attempts=2,
            )
        except Exception:
            log.warning("לא ניתן היה למחוק את קובץ המרת ה-Word הזמני (%s).", temp_id)


def merge_graphical_slides_into_pdf(
    service, base_pdf_bytes: bytes, slide_entries: list[dict]
) -> bytes:
    """מצרף את עמודי השקופיות הגרפיות המקוריים (עם שכבת הטקסט ה-Selectable שבהם) לסוף ה-PDF של MaxStudy."""
    if not slide_entries:
        return base_pdf_bytes

    merged = fitz.open(stream=base_pdf_bytes, filetype="pdf")
    try:
        for entry in sorted(slide_entries, key=lambda x: natural_sort_key(x["name"])):
            fid = entry.get("file_id")
            mime = entry.get("mime_type")
            if not fid:
                continue
            if mime == "application/pdf":
                slide_bytes = download_bytes(service, fid)
            elif mime == GSLIDES_MIME:
                slide_bytes = export_bytes(service, fid, "application/pdf")
            else:
                continue

            slide_doc = fitz.open(stream=slide_bytes, filetype="pdf")
            try:
                pages_with_text = sum(
                    1 for p in slide_doc if len(p.get_text("text").strip()) >= 15
                )
                if pages_with_text > 0:
                    log.info(
                        "  מצרף %d שקופיות גרפיות מקוריות עם טקסט Selectable (%d/%d שקופיות): %s",
                        len(slide_doc),
                        pages_with_text,
                        len(slide_doc),
                        entry["name"],
                    )
                else:
                    log.warning(
                        "  מצרף %d שקופיות גרפיות (%s) — במצגת המקורית אין שכבת טקסט Selectable (הטקסט ה-Selectable צורף מעליהן).",
                        len(slide_doc),
                        entry["name"],
                    )
                merged.insert_pdf(slide_doc)
            finally:
                slide_doc.close()

        return merged.tobytes(garbage=3, deflate=True)
    finally:
        merged.close()


def load_state(service, state_folder_id: str) -> tuple[dict, str | None]:
    q = f"'{state_folder_id}' in parents and name = '{STATE_FILE_NAME}' and trashed = false"
    files = _drive_call_with_retry(
        service,
        lambda: service.files()
        .list(q=q, fields="files(id)", supportsAllDrives=True, includeItemsFromAllDrives=True)
        .execute()
        .get("files", []),
        "טעינת state.json",
    )
    if not files:
        return {"folders": {}}, None
    state_file_id = files[0]["id"]
    raw = download_bytes(service, state_file_id).decode("utf-8")
    return json.loads(raw), state_file_id


def save_state(
    service, state_folder_id: str, state: dict, state_file_id: str | None
) -> str:
    content = json.dumps(state, ensure_ascii=False, indent=2)
    return upsert_text_file(service, state_folder_id, STATE_FILE_NAME, content, state_file_id)


# ---------------------------------------------------------------------------
# Text quality, bidi normalization, footnote cleanup & classification
# ---------------------------------------------------------------------------

def natural_sort_key(text: str):
    return [int(p) if p.isdigit() else p.lower() for p in re.split(r"(\d+)", text)]


def format_doc_title(folder_name: str) -> str:
    """ממיר 'הרצאה 5 - הובס...' ל-'05 - הובס...' למיון נוח."""
    m = re.match(r"^(?:הרצאה|שיעור)\s*(\d+)\s*[-–:]\s*(.+)$", folder_name.strip())
    if m:
        num = int(m.group(1))
        rest = m.group(2).strip()
        return f"{num:02d} - {rest}"
    return folder_name.strip()


def is_maxstudy_source(display_path: str) -> bool:
    return "maxstudy" in display_path.lower()


def is_maxstudy_summary(display_path: str) -> bool:
    lower = display_path.lower()
    return "maxstudy" in lower and ("סיכום" in lower or "summary" in lower)


def classify_file(display_path: str, mime_type: str) -> str:
    lower = display_path.lower()
    if "maxstudy" in lower:
        return "transcript"
    if mime_type in IMAGE_MIMES or "סיכום" in lower or "מחברת" in lower or "summary" in lower:
        return "summary"
    if "מאמר" in lower or "article" in lower:
        return "article"
    if "תמלול" in lower or "transcript" in lower:
        return "transcript"
    if "מצגת" in lower or "slides" in lower or mime_type == GSLIDES_MIME:
        return "slides"
    return "article"


def strip_bidi_controls(text: str) -> str:
    return BIDI_CONTROLS_RE.sub("", text)


def clean_ocr_footnotes(text: str) -> str:
    """ממיר הפניות הערות שוליים בפורמט LaTeX (כמו $^{20}$, $^5$$^2$, ^26) ל-[20], ומונע שבירת מספור הערות ב-Markdown."""
    text = re.sub(
        r"(?:\$\^\{?\d+\}?\$){2,}",
        lambda m: "[" + "".join(re.findall(r"\d+", m.group(0))) + "]",
        text,
    )
    text = re.sub(r"\$\^\{?(\d+)\}?\$", r"[\1]", text)
    text = re.sub(r"(?<!\w)\^(\d{1,3})(?!\w)", r"[\1]", text)
    text = re.sub(r"(?m)^(\d{2,3})\.\s+", r"[\1] ", text)
    return text


def _line_has_inverted_parens(line: str) -> bool:
    for open_ch, close_ch in (("(", ")"), ("[", "]")):
        if open_ch not in line and close_ch not in line:
            continue
        depth = 0
        for ch in line:
            if ch == open_ch:
                depth += 1
            elif ch == close_ch:
                depth -= 1
            if depth < 0:
                return True
    return False


def _fix_visual_brackets_if_inverted(line: str) -> str:
    """מתקן סוגריים הפוכים (כמו ')טקסט(') בשורה שחולצה מ-PDF בסדר חזותי."""
    for open_ch, close_ch in (("(", ")"), ("[", "]"), ("{", "}")):
        if open_ch not in line or close_ch not in line:
            continue
        if line.count(open_ch) != line.count(close_ch):
            continue
        depth = 0
        went_negative = False
        for ch in line:
            if ch == open_ch:
                depth += 1
            elif ch == close_ch:
                depth -= 1
            if depth < 0:
                went_negative = True
                break
        if went_negative:
            rev_depth = 0
            rev_ok = True
            for ch in line:
                if ch == close_ch:
                    rev_depth += 1
                elif ch == open_ch:
                    rev_depth -= 1
                if rev_depth < 0:
                    rev_ok = False
                    break
            if rev_ok and rev_depth == 0:
                line = line.translate(str.maketrans({open_ch: close_ch, close_ch: open_ch}))
    return line


def format_plain_text_to_markdown(raw_txt: str, file_name: str) -> str:
    """שומר על פסקאות קריאות בקובצי .txt בלי להישען על nl2br."""
    text = strip_bidi_controls(raw_txt).replace("\r\n", "\n").replace("\r", "\n").strip()
    if file_name.lower().endswith(".txt"):
        text = re.sub(r"\n+", "\n\n", text)
    return text


def check_extracted_text_quality(text: str, num_pages: int) -> tuple[bool, str]:
    """בודק האם שכבת הטקסט ב-PDF נקייה ותקינה (כולל זיהוי שכבת RTL שבורה מ-InDesign)."""
    non_ws = re.sub(r"\s+", "", text)
    if len(non_ws) < max(80, num_pages * 35):
        return False, "מעט מדי טקסט (סריקה/תמונה)"

    bad_scripts = re.findall(r"[\u0400-\u04FF\u4E00-\u9FFF]", non_ws)
    if len(bad_scripts) / len(non_ws) > 0.005:
        return False, "תווים זרים/משובשים"

    valid_chars = re.findall(
        r"[\u0590-\u05FFA-Za-z\u00C0-\u00FF0-9.,;:!?\"'׳״()\[\]{}\-–—/\\@#$%^&*+=<>•·|~]",
        non_ws,
    )
    if len(valid_chars) / len(non_ws) < 0.94:
        return False, "שיעור גבוה של תווים לא תקינים"

    tokens = text.split()
    word_tokens = []
    clean_words = 0
    pure_hebrew = re.compile(r"^[\u0590-\u05FF׳״'\"\-]+$")
    pure_latin = re.compile(r"^[A-Za-z\u00C0-\u00FF'\-]+$")
    pure_number = re.compile(r"^[\d.,:/\-–—%$₪]+$")

    for tok in tokens:
        if tok.startswith("http://") or tok.startswith("https://"):
            continue
        cleaned = tok.strip(".,;:!?()[]{}\"'״׳-–—•·*/\\")
        if not cleaned or pure_number.match(cleaned):
            continue
        word_tokens.append(cleaned)
        if pure_hebrew.match(cleaned) or pure_latin.match(cleaned):
            clean_words += 1

    if len(word_tokens) < 15:
        return False, "מעט מדי מילים מזוהות"

    if (clean_words / len(word_tokens)) < 0.78:
        return False, "אחוז נמוך של מילים תקינות (OCR משובש)"

    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    total_lines = max(1, len(lines))

    leading_punct_re = re.compile(r"^(?:\.(?!\.)|[,;:!?)\]])")
    leading_punct_lines = sum(1 for ln in lines if leading_punct_re.match(ln))
    if leading_punct_lines >= 4 and (leading_punct_lines / total_lines) > 0.03:
        return False, "שכבת RTL שבורה (פיסוק בתחילת שורות)"

    paren_lines = [ln for ln in lines if "(" in ln or ")" in ln or "[" in ln or "]" in ln]
    inverted_paren_lines = sum(1 for ln in paren_lines if _line_has_inverted_parens(ln))
    if inverted_paren_lines >= 3 and (
        inverted_paren_lines / max(1, len(paren_lines)) > 0.20
    ):
        return False, "שכבת RTL שבורה (סוגריים הפוכים)"

    stuck_hebrew = [
        w
        for w in word_tokens
        if pure_hebrew.match(w) and "-" not in w and len(w) >= 16
    ]
    if len(stuck_hebrew) >= 3:
        return False, "שכבת טקסט שבורה (מילים עבריות דבוקות בלי רווח)"

    spaced_niqqud = re.findall(r"[\u05B0-\u05C7]\s+[\u05D0-\u05EA]", text)
    if len(spaced_niqqud) >= 5:
        return False, "שכבת טקסט שבורה (ניקוד מפורק עם רווחים)"

    return True, "תקין"


def extract_clean_pdf_text(doc: fitz.Document) -> str:
    """מחלץ טקסט מ-PDF דיגיטלי תקין תוך איחוד מילים לשורות ופסקאות רציפות."""
    pages_output: list[str] = []
    bullet_re = re.compile(r"^(?:[•▪◦‣\-–—*]|\d+[.)]|[א-ת][.)])\s+")

    for page in doc:
        page_dict = page.get_text(
            "dict",
            flags=fitz.TEXT_PRESERVE_WHITESPACE | fitz.TEXT_DEHYPHENATE,
        )
        spans = []
        seq = 0
        for block in page_dict.get("blocks", []):
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    raw = strip_bidi_controls(span.get("text", ""))
                    if not raw or not raw.strip():
                        continue
                    x0, y0, x1, y1 = span["bbox"]
                    size = float(span.get("size", 11.0)) or 11.0
                    spans.append(
                        {
                            "text": raw,
                            "x0": x0,
                            "y0": y0,
                            "x1": x1,
                            "y1": y1,
                            "y_mid": (y0 + y1) / 2.0,
                            "x_mid": (x0 + x1) / 2.0,
                            "size": size,
                            "seq": seq,
                        }
                    )
                    seq += 1

        if not spans:
            continue

        spans_by_y = sorted(spans, key=lambda s: (s["y_mid"], s["seq"]))
        visual_lines: list[dict] = []
        for sp in spans_by_y:
            placed = False
            for vl in reversed(visual_lines[-6:]):
                tol = max(3.0, min(vl["size"], sp["size"]) * 0.45)
                if abs(sp["y_mid"] - vl["y_mid"]) <= tol:
                    vl["spans"].append(sp)
                    vl["y0"] = min(vl["y0"], sp["y0"])
                    vl["y1"] = max(vl["y1"], sp["y1"])
                    vl["x0"] = min(vl["x0"], sp["x0"])
                    vl["x1"] = max(vl["x1"], sp["x1"])
                    vl["y_mid"] = (vl["y0"] + vl["y1"]) / 2.0
                    placed = True
                    break
            if not placed:
                visual_lines.append(
                    {
                        "spans": [sp],
                        "y0": sp["y0"],
                        "y1": sp["y1"],
                        "x0": sp["x0"],
                        "x1": sp["x1"],
                        "y_mid": sp["y_mid"],
                        "size": sp["size"],
                    }
                )

        visual_lines.sort(key=lambda vl: vl["y0"])

        built_lines: list[dict] = []
        for vl in visual_lines:
            line_spans = sorted(vl["spans"], key=lambda s: s["seq"])
            heb_spans = [s for s in line_spans if re.search(r"[\u0590-\u05FF]", s["text"])]
            if len(heb_spans) >= 2 and heb_spans[0]["x_mid"] < heb_spans[-1]["x_mid"]:
                line_spans = sorted(vl["spans"], key=lambda s: -s["x1"])

            pieces: list[str] = []
            for sp in line_spans:
                t = sp["text"]
                if not pieces:
                    pieces.append(t.lstrip())
                else:
                    prev = pieces[-1]
                    needs_space = (
                        not prev.endswith((" ", "\t", "(", "[", '"', "'", "״", "׳", "/", "-"))
                        and not t.startswith((" ", "\t", ",", ".", ";", ":", "!", "?", ")", "]"))
                    )
                    if needs_space:
                        pieces.append(" " + t.lstrip())
                    else:
                        pieces.append(t)

            line_text = re.sub(r"[ \t]{2,}", " ", "".join(pieces)).strip()
            line_text = _fix_visual_brackets_if_inverted(line_text)
            line_text = re.sub(r"([,;:])([\u0590-\u05FF])", r"\1 \2", line_text)
            line_text = re.sub(r"([\u0590-\u05FF])\.([\u0590-\u05FF])", r"\1. \2", line_text)
            if not line_text:
                continue

            avg_size = sum(s["size"] for s in vl["spans"]) / len(vl["spans"])
            built_lines.append(
                {
                    "text": line_text,
                    "y0": vl["y0"],
                    "y1": vl["y1"],
                    "width": vl["x1"] - vl["x0"],
                    "size": avg_size,
                }
            )

        if not built_lines:
            continue

        max_width = max(l["width"] for l in built_lines) or 1.0
        paragraphs: list[str] = [built_lines[0]["text"]]

        for prev_l, cur_l in zip(built_lines, built_lines[1:]):
            gap = cur_l["y0"] - prev_l["y1"]
            size_change = abs(cur_l["size"] - prev_l["size"]) >= 1.5
            is_bullet = bool(bullet_re.match(cur_l["text"]))
            prev_short_end = (
                prev_l["width"] < max_width * 0.78
                and prev_l["text"].endswith((".", "!", "?", ":"))
            )
            big_gap = gap > max(prev_l["size"], cur_l["size"]) * 0.65

            if big_gap or size_change or is_bullet or prev_short_end:
                paragraphs.append(cur_l["text"])
            else:
                paragraphs[-1] = paragraphs[-1] + " " + cur_l["text"]

        pages_output.append("\n\n".join(paragraphs))

    return "\n\n".join(pages_output).strip()


# ---------------------------------------------------------------------------
# Extraction (PNG visual OCR + Slides anchor & sanity check + Handwriting)
# ---------------------------------------------------------------------------

def render_page_png(page: fitz.Page, scale: float = 2.0) -> bytes:
    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
    return pix.tobytes("png")


def _extract_hebrew_anchor_words(texts: list[str]) -> set[str]:
    words = set()
    for t in texts:
        for w in re.findall(r"[\u05D0-\u05EA]{4,}", t):
            words.add(w)
    return words


def _slides_batch_looks_valid(
    output_text: str, start_page: int, end_page: int, raw_texts: list[str]
) -> tuple[bool, str]:
    missing_nums = [
        n
        for n in range(start_page, end_page + 1)
        if not re.search(rf"שקופית\s*{n}\b", output_text)
    ]
    if missing_nums:
        return False, f"חסרות כותרות לשקופיות {missing_nums}"

    ref_words = _extract_hebrew_anchor_words(raw_texts)
    if len(ref_words) >= 15:
        out_words = _extract_hebrew_anchor_words([output_text])
        overlap = len(ref_words & out_words) / len(ref_words)
        if overlap < 0.45:
            return False, f"חפיפת מילים נמוכה מול טקסט השקופית ({overlap:.0%})"

    return True, "תקין"


def _run_slides_batch(
    runner: GeminiRunner,
    doc: fitz.Document,
    start: int,
    end: int,
    total_pages: int,
) -> tuple[str, list[str]]:
    contents: list = []
    batch_raw_texts: list[str] = []

    for idx in range(start, end):
        page_num = idx + 1
        page = doc[idx]
        png_bytes = render_page_png(page, scale=2.0)
        raw_txt = strip_bidi_controls(page.get_text("text")).strip()
        batch_raw_texts.append(raw_txt)

        contents.append(f"--- שקופית {page_num} מתוך {total_pages} ---")
        contents.append(types.Part.from_bytes(data=png_bytes, mime_type="image/png"))
        if len(raw_txt) >= 15:
            contents.append(
                f"טקסט גולמי משכבת ה-PDF של שקופית {page_num} "
                f"(לעוגן ואימות מילים בלבד; ייתכן שסדר הפיסוק בו משובש וטקסט בתוך איורים חסר):\n{raw_txt}"
            )

    prompt = SLIDES_PDF_PROMPT.format(
        start_page=start + 1,
        end_page=end,
        total_pages=total_pages,
    )
    contents.append(prompt)
    result = strip_bidi_controls(runner.generate(contents, disable_thinking=True))
    return result, batch_raw_texts


def extract_slides_pdf(
    runner: GeminiRunner,
    pdf_bytes: bytes,
    file_name: str,
    progress_callback: Callable[[int, int, int, str], None] | None = None,
) -> tuple[str, bool]:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    num_pages = len(doc)
    pages_with_text = sum(1 for p in doc if len(p.get_text("text").strip()) >= 15)
    has_selectable_text = num_pages > 0 and (pages_with_text / num_pages) >= 0.5

    log.info(
        "  [מצגת PDF] מפענח כתמונות PNG + עוגן טקסט במנות של %d שקופיות (%d שקופיות, %d עם טקסט Selectable): %s",
        SLIDES_CHUNK_PAGES,
        num_pages,
        pages_with_text,
        file_name,
    )

    chunks_output: list[str] = []
    for start in range(0, num_pages, SLIDES_CHUNK_PAGES):
        end = min(start + SLIDES_CHUNK_PAGES, num_pages)
        log.info("    מעבד שקופיות %d-%d מתוך %d...", start + 1, end, num_pages)
        if progress_callback:
            progress_callback(start + 1, end, num_pages, "שקופיות")
        chunk_text, batch_raw_texts = _run_slides_batch(runner, doc, start, end, num_pages)
        ok, reason = _slides_batch_looks_valid(chunk_text, start + 1, end, batch_raw_texts)

        if not ok and (end - start) > 1:
            log.warning(
                "    אזהרת שפיות בשקופיות %d-%d (%s) — מפענח מחדש שקופית-שקופית...",
                start + 1,
                end,
                reason,
            )
            single_parts: list[str] = []
            for s_idx in range(start, end):
                log.info("      מפענח בנפרד שקופית %d מתוך %d...", s_idx + 1, num_pages)
                s_text, _ = _run_slides_batch(runner, doc, s_idx, s_idx + 1, num_pages)
                single_parts.append(s_text)
            chunk_text = "\n\n".join(single_parts)

        chunks_output.append(chunk_text)

    doc.close()
    return "\n\n".join(chunks_output).strip(), has_selectable_text


def extract_handwriting_pdf(
    handwriting_runner: GeminiRunner,
    pdf_bytes: bytes,
    file_name: str,
    progress_callback: Callable[[int, int, int, str], None] | None = None,
) -> str:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    num_pages = len(doc)
    raw_pages = [page.get_text("text") for page in doc]
    full_text = "\n\n".join(raw_pages)

    is_clean, _ = check_extracted_text_quality(full_text, num_pages)
    if is_clean:
        log.info("  [סיכום PDF מודפס] חילוץ מקומי (%d עמודים): %s", num_pages, file_name)
        clean_text = extract_clean_pdf_text(doc)
        doc.close()
        return clean_text

    log.info(
        '  [סיכום בכתב יד PDF] מפענח כתמונות PNG ברזולוציה גבוהה במנות של %d עמודים (%d עמודים סה"כ): %s',
        HANDWRITING_CHUNK_PAGES,
        num_pages,
        file_name,
    )
    chunks_output: list[str] = []
    for start in range(0, num_pages, HANDWRITING_CHUNK_PAGES):
        end = min(start + HANDWRITING_CHUNK_PAGES, num_pages)
        log.info("    מפענח כתב יד עמודים %d-%d מתוך %d...", start + 1, end, num_pages)
        if progress_callback:
            progress_callback(start + 1, end, num_pages, "עמודים")
        contents: list = []
        for idx in range(start, end):
            contents.append(f"--- עמוד {idx + 1} מתוך {num_pages} ---")
            contents.append(
                types.Part.from_bytes(
                    data=render_page_png(doc[idx], scale=2.5),
                    mime_type="image/png",
                )
            )
        contents.append(HANDWRITING_PROMPT)
        chunk_text = handwriting_runner.generate(contents, disable_thinking=False)
        chunks_output.append(strip_bidi_controls(chunk_text))

    doc.close()
    return "\n\n".join(chunks_output).strip()


def extract_article_pdf(
    runner: GeminiRunner,
    pdf_bytes: bytes,
    file_name: str,
    progress_callback: Callable[[int, int, int, str], None] | None = None,
) -> str:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    num_pages = len(doc)
    raw_pages = [page.get_text("text") for page in doc]
    full_text = "\n\n".join(raw_pages)

    is_clean, reason = check_extracted_text_quality(full_text, num_pages)
    if is_clean:
        log.info("  [PDF טקסט חי תקין] חילוץ מקומי (%d עמודים): %s", num_pages, file_name)
        clean_text = extract_clean_pdf_text(doc)
        doc.close()
        return clean_text

    log.info(
        '  [PDF ל-Gemini OCR — %s] מפענח כתמונות PNG במנות של %d עמודים (%d עמודים סה"כ): %s',
        reason,
        PDF_CHUNK_PAGES,
        num_pages,
        file_name,
    )
    chunks_output: list[str] = []
    for start in range(0, num_pages, PDF_CHUNK_PAGES):
        end = min(start + PDF_CHUNK_PAGES, num_pages)
        log.info("    מעבד עמודים %d-%d מתוך %d...", start + 1, end, num_pages)
        if progress_callback:
            progress_callback(start + 1, end, num_pages, "עמודים")
        contents: list = []
        for idx in range(start, end):
            contents.append(f"--- עמוד {idx + 1} מתוך {num_pages} ---")
            contents.append(
                types.Part.from_bytes(
                    data=render_page_png(doc[idx], scale=2.5),
                    mime_type="image/png",
                )
            )
        contents.append(OCR_PDF_PROMPT)
        chunk_text = runner.generate(contents, disable_thinking=True)
        chunks_output.append(clean_ocr_footnotes(strip_bidi_controls(chunk_text)))

    doc.close()
    return "\n\n".join(chunks_output).strip()


def extract_image(
    handwriting_runner: GeminiRunner, img_bytes: bytes, mime_type: str, file_name: str
) -> str:
    log.info("  [תמונה / כתב יד] מפענח דרך Gemini: %s", file_name)
    normalized_mime = "image/jpeg" if mime_type == "image/jpg" else mime_type
    result = handwriting_runner.generate(
        [
            types.Part.from_bytes(data=img_bytes, mime_type=normalized_mime),
            HANDWRITING_PROMPT,
        ],
        disable_thinking=False,
    )
    return strip_bidi_controls(result)


_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _w_tag(local: str) -> str:
    return f"{{{_W_NS}}}{local}"


def _extract_docx_paragraph_text(p_el: ET.Element) -> str:
    """מחלץ טקסט מתוך אלמנט פסקה <w:p> ב-Word תוך שמירה על מעברי שורה והפניות להערות שוליים."""
    parts: list[str] = []
    skip_tags = {
        _w_tag("pPr"),
        _w_tag("rPr"),
        _w_tag("del"),
        _w_tag("delText"),
        _w_tag("instrText"),
        _w_tag("fldChar"),
        _w_tag("proofErr"),
        _w_tag("bookmarkStart"),
        _w_tag("bookmarkEnd"),
        _w_tag("moveFrom"),
    }

    def _walk(node: ET.Element) -> None:
        tag = node.tag
        if tag in skip_tags:
            return
        if tag == _w_tag("t"):
            if node.text:
                parts.append(node.text)
            return
        if tag == _w_tag("tab"):
            parts.append(" ")
            return
        if tag in (_w_tag("br"), _w_tag("cr")):
            parts.append("\n")
            return
        if tag == _w_tag("noBreakHyphen"):
            parts.append("-")
            return
        if tag in (_w_tag("footnoteReference"), _w_tag("endnoteReference")):
            ref_id = node.attrib.get(_w_tag("id"), "")
            if ref_id.isdigit() and int(ref_id) > 0:
                parts.append(f"[{ref_id}]")
            return
        for child in node:
            _walk(child)

    for child in p_el:
        _walk(child)

    raw = strip_bidi_controls("".join(parts))
    lines = [re.sub(r"[ \t]{2,}", " ", ln).strip() for ln in raw.split("\n")]
    return "\n".join(ln for ln in lines if ln).strip()


def _format_docx_paragraph(p_el: ET.Element) -> str:
    text = _extract_docx_paragraph_text(p_el)
    if not text:
        return ""

    pPr = p_el.find(_w_tag("pPr"))
    style_val = ""
    is_list_item = False
    if pPr is not None:
        pStyle = pPr.find(_w_tag("pStyle"))
        if pStyle is not None:
            style_val = (pStyle.attrib.get(_w_tag("val")) or "").strip()
        is_list_item = pPr.find(_w_tag("numPr")) is not None

    style_lower = style_val.lower()
    if any(tok in style_lower for tok in ("list", "bullet", "רשימה")):
        is_list_item = True

    heading_match = re.match(r"^(?:heading|כותרת)\s*([1-6])$", style_lower)
    if style_lower in ("title", "subtitle") or (heading_match and int(heading_match.group(1)) <= 2):
        return f"#### {text}"
    if heading_match:
        return f"##### {text}"
    if is_list_item and not re.match(r"^(?:[-*•]|\d+[.)]|\[\d+\])\s*", text):
        return f"- {text}"
    return text


def _extract_docx_table_markdown(tbl_el: ET.Element) -> str:
    rows: list[list[str]] = []
    for tr in tbl_el.findall(_w_tag("tr")):
        row_cells: list[str] = []
        for tc in tr.findall(_w_tag("tc")):
            cell_paras = [
                _extract_docx_paragraph_text(p)
                for p in tc.findall(_w_tag("p"))
            ]
            cell_text = " ".join(p for p in cell_paras if p)
            cell_text = cell_text.replace("\n", " ").replace("|", "\\|").strip()
            row_cells.append(cell_text)
        if any(row_cells):
            rows.append(row_cells)

    if not rows:
        return ""

    col_count = max(len(r) for r in rows)
    normalized = [r + [""] * (col_count - len(r)) for r in rows]
    md_lines = [
        "| " + " | ".join(normalized[0]) + " |",
        "| " + " | ".join(["---"] * col_count) + " |",
    ]
    for r in normalized[1:]:
        md_lines.append("| " + " | ".join(r) + " |")
    return "\n".join(md_lines)


def _extract_docx_notes(zf: zipfile.ZipFile, member_name: str, note_tag: str) -> list[str]:
    if member_name not in zf.namelist():
        return []
    root = ET.fromstring(zf.read(member_name))
    notes: list[str] = []
    for note in root.findall(_w_tag(note_tag)):
        note_type = (note.attrib.get(_w_tag("type")) or "").lower()
        if note_type in ("separator", "continuationseparator", "continuationnotice"):
            continue
        note_id = note.attrib.get(_w_tag("id"), "")
        if not (note_id.isdigit() and int(note_id) > 0):
            continue
        paras = [_extract_docx_paragraph_text(p) for p in note.findall(_w_tag("p"))]
        body = " ".join(p for p in paras if p).strip()
        if body:
            notes.append(f"[{note_id}] {body}")
    return notes


def extract_docx_markdown(docx_bytes: bytes) -> str:
    """מחלץ טקסט, כותרות, רשימות, טבלאות והערות שוליים מקובץ Word (.docx) ללא תלות בספרייה חיצונית."""
    with zipfile.ZipFile(io.BytesIO(docx_bytes)) as zf:
        if "word/document.xml" not in zf.namelist():
            raise ValueError("קובץ ה-docx אינו מכיל word/document.xml.")
        doc_root = ET.fromstring(zf.read("word/document.xml"))
        body = doc_root.find(_w_tag("body"))
        if body is None:
            return ""

        blocks: list[str] = []
        for child in body:
            if child.tag == _w_tag("p"):
                formatted = _format_docx_paragraph(child)
                if formatted:
                    blocks.append(formatted)
            elif child.tag == _w_tag("tbl"):
                tbl_md = _extract_docx_table_markdown(child)
                if tbl_md:
                    blocks.append(tbl_md)
            elif child.tag == _w_tag("sdt"):
                sdt_content = child.find(_w_tag("sdtContent"))
                if sdt_content is not None:
                    for sub in sdt_content:
                        if sub.tag == _w_tag("p"):
                            formatted = _format_docx_paragraph(sub)
                            if formatted:
                                blocks.append(formatted)
                        elif sub.tag == _w_tag("tbl"):
                            tbl_md = _extract_docx_table_markdown(sub)
                            if tbl_md:
                                blocks.append(tbl_md)

        footnotes = _extract_docx_notes(zf, "word/footnotes.xml", "footnote")
        endnotes = _extract_docx_notes(zf, "word/endnotes.xml", "endnote")
        all_notes = footnotes + endnotes
        if all_notes:
            blocks.append("#### הערות שוליים")
            blocks.extend(all_notes)

    return "\n\n".join(blocks).strip()


def extract_file_content(
    service,
    flash_runner: GeminiRunner,
    handwriting_runner: GeminiRunner,
    file_meta: dict,
    category: str,
    progress_callback: Callable[[int, int, int, str], None] | None = None,
    state_folder_id: str | None = None,
) -> tuple[str | None, dict]:
    mime = file_meta["mimeType"]
    fid = file_meta["id"]
    name = file_meta["display_path"]

    if mime == "application/pdf":
        pdf_bytes = download_bytes(service, fid)
        if category == "slides":
            text, has_selectable = extract_slides_pdf(
                flash_runner, pdf_bytes, name, progress_callback=progress_callback
            )
            return text, {"has_selectable_text": has_selectable}
        if category == "summary":
            return (
                extract_handwriting_pdf(
                    handwriting_runner, pdf_bytes, name, progress_callback=progress_callback
                ),
                {},
            )
        return (
            extract_article_pdf(
                flash_runner, pdf_bytes, name, progress_callback=progress_callback
            ),
            {},
        )

    if mime == GSLIDES_MIME:
        pdf_bytes = export_bytes(service, fid, "application/pdf")
        text, has_selectable = extract_slides_pdf(
            flash_runner, pdf_bytes, name, progress_callback=progress_callback
        )
        return text, {"has_selectable_text": has_selectable}

    if mime in IMAGE_MIMES:
        return extract_image(handwriting_runner, download_bytes(service, fid), mime, name), {}

    if mime == GDOC_MIME:
        log.info("  [Google Doc] מייצא טקסט: %s", name)
        raw_txt = export_bytes(service, fid, "text/plain").decode("utf-8", errors="replace")
        return format_plain_text_to_markdown(raw_txt, name + ".txt"), {}

    name_lower = name.lower()
    if mime == DOCX_MIME or name_lower.endswith(".docx"):
        log.info("  [Word .docx] מחלץ טקסט מקומית: %s", name)
        docx_bytes = download_bytes(service, fid)
        try:
            return extract_docx_markdown(docx_bytes), {}
        except (zipfile.BadZipFile, ET.ParseError, ValueError) as e:
            log.warning(
                "  חילוץ מקומי של %s נכשל (%s) — מנסה המרה דרך Google Docs...",
                name,
                e,
            )
            raw_txt = convert_word_file_to_text_via_drive(service, fid, state_folder_id, name)
            return format_plain_text_to_markdown(raw_txt, name + ".txt"), {}

    if mime == DOC_MIME or name_lower.endswith(".doc"):
        log.info("  [Word .doc] ממיר דרך Google Docs ומייצא טקסט: %s", name)
        raw_txt = convert_word_file_to_text_via_drive(service, fid, state_folder_id, name)
        return format_plain_text_to_markdown(raw_txt, name + ".txt"), {}

    if mime == "text/plain" or name_lower.endswith((".txt", ".md")):
        log.info("  [קובץ טקסט] קורא ישירות: %s", name)
        raw_txt = download_bytes(service, fid).decode("utf-8", errors="replace")
        return format_plain_text_to_markdown(raw_txt, name), {}

    log.warning("  מדלג על סוג קובץ לא נתמך (%s): %s", mime, name)
    return None, {}


# ---------------------------------------------------------------------------
# HTML Document Assembly (RTL)
# ---------------------------------------------------------------------------

SECTION_META = {
    "summary": (
        "סיכום השיעור שלי",
        "סוג מקור: סיכום אישי של התלמידה (כתב יד או טקסט) — משקף את הבנת השיעור ועשוי להכיל קיצורים או אי-דיוקים; במקרה של סתירה יש להצליב מול המאמר והתמלול.",
    ),
    "transcript": (
        "תמלול ההרצאה",
        "סוג מקור: תמלול דברי המרצה בכיתה — כולל הסברים, דוגמאות ופרשנות להקשר הקורס.",
    ),
    "slides": (
        "מצגת השיעור",
        "סוג מקור: מצגת השיעור — נקודות מפתח, טבלאות ותיאורים מילוליים של תרשימים ואיורים שהוצגו בהרצאה.",
    ),
    "article": (
        "מאמרים וחומרי קריאה",
        "סוג מקור: מאמר קריאה אקדמי קנוני — מקור סמכותי ראשי לנושא השיעור.",
    ),
}

NLM_SECTION_ORDER = ("summary", "transcript", "slides", "article")
MAXSTUDY_SECTION_ORDER = ("summary", "transcript", "article", "slides")


def add_rtl_to_html_blocks(rendered_html: str) -> str:
    """מוסיף dir="rtl" לכל תגיות הבלוק, הרשימות והטבלאות ש-markdown יוצר, למניעת היפוך סוגריים ופיסוק."""
    block_tags = r"p|h[1-6]|ul|ol|li|blockquote|table|tr|th|td|div"

    def _inject(match: re.Match) -> str:
        tag = match.group(1)
        attrs = match.group(2) or ""
        if re.search(r"\bdir\s*=", attrs, flags=re.IGNORECASE):
            return match.group(0)
        return f'<{tag} dir="rtl"{attrs}>'

    return re.sub(
        rf"<({block_tags})\b([^>]*)>",
        _inject,
        rendered_html,
        flags=re.IGNORECASE,
    )


def build_lecture_html(
    doc_title: str,
    sections_data: dict[str, list[tuple[str, str]]],
    section_order: tuple[str, ...] = NLM_SECTION_ORDER,
    attached_graphical_slides: list[str] | None = None,
) -> str:
    parts = [
        "<!DOCTYPE html>",
        '<html lang="he" dir="rtl">',
        '<head><meta charset="utf-8">',
        "<style>",
        "body, p, li, ul, ol, h1, h2, h3, h4, h5, h6, td, th, blockquote { font-family: Arial, sans-serif; direction: rtl; text-align: right; }",
        "body { line-height: 1.6; color: #212121; }",
        "h1 { color: #1a237e; border-bottom: 2px solid #1a237e; padding-bottom: 6px; }",
        "h2 { color: #283593; margin-top: 28px; margin-bottom: 6px; }",
        "h3 { color: #455a64; margin-top: 18px; }",
        "h4 { color: #37474f; margin-top: 14px; }",
        ".source-note { color: #546e7a; font-size: 0.9em; font-style: italic; margin-top: 0; margin-bottom: 12px; }",
        "table { border-collapse: collapse; width: 100%; margin: 12px 0; direction: rtl; }",
        "th, td { border: 1px solid #cfd8dc; padding: 6px 8px; text-align: right; }",
        "th { background-color: #eceff1; }",
        '</style></head><body dir="rtl">',
        f'<h1 dir="rtl">{html.escape(doc_title)}</h1>',
    ]

    slides_section_rendered = False

    for key in section_order:
        items = sections_data.get(key, [])
        if not items:
            continue
        heading, meta_note = SECTION_META[key]
        parts.append(f'<h2 dir="rtl">{html.escape(heading)}</h2>')
        parts.append(f'<p class="source-note" dir="rtl">[{html.escape(meta_note)}]</p>')
        for item_name, md_text in items:
            clean_name = Path(item_name).stem
            parts.append(f'<h3 dir="rtl">{html.escape(clean_name)}</h3>')
            cleaned_md = clean_ocr_footnotes(strip_bidi_controls(md_text))
            rendered = markdown.markdown(cleaned_md, extensions=["extra"])
            parts.append(add_rtl_to_html_blocks(rendered))
        if key == "slides":
            slides_section_rendered = True
            if attached_graphical_slides:
                parts.append(
                    '<p class="source-note" dir="rtl">'
                    "[בעמודים הבאים מצורפות השקופיות הגרפיות המקוריות של המצגת.]"
                    "</p>"
                )

    if attached_graphical_slides and not slides_section_rendered:
        parts.append('<h2 dir="rtl">מצגת השיעור</h2>')
        names_list = ", ".join(Path(n).stem for n in attached_graphical_slides)
        parts.append(
            f'<p class="source-note" dir="rtl">'
            f"[בעמודים הבאים מצורפת המצגת הגרפית המקורית ({html.escape(names_list)}) עם טקסט Selectable.]"
            f"</p>"
        )

    parts.append("</body></html>")
    return "\n".join(parts)


def group_entries_by_section(
    service, entries: list[dict]
) -> dict[str, list[tuple[str, str]]]:
    sections_data: dict[str, list[tuple[str, str]]] = {k: [] for k in SECTION_META}
    ordered = sorted(entries, key=lambda x: natural_sort_key(x["name"]))
    for entry in ordered:
        md_text = download_bytes(service, entry["cache_file_id"]).decode("utf-8")
        sections_data[entry["category"]].append((entry["name"], md_text))
    return sections_data


# ---------------------------------------------------------------------------
# Main Sync Orchestration
# ---------------------------------------------------------------------------

def parse_force_mode(scan_only: bool) -> str:
    """מחזיר מצב אכיפה: 'none' (רגיל), 'rebuild' (בניית פלטים מהמטמון), או 'full' (סנכרון מלא כולל OCR)."""
    if scan_only:
        return "none"
    raw = (os.getenv("FORCE_MODE") or os.getenv("FORCE_RESYNC") or "none").strip().lower()
    if raw in ("full", "all", "ocr", "1", "true", "yes"):
        return "full"
    if raw in ("rebuild", "outputs", "docs"):
        return "rebuild"
    return "none"


def run_sync():
    target_lecture = os.getenv("TARGET_LECTURE", "").strip()
    scan_only = os.getenv("SCAN_ONLY", "").strip().lower() in ("1", "true", "yes")
    force_mode = parse_force_mode(scan_only)

    if scan_only:
        initial_stage = "מרעננת רשימת שיעורים..."
    elif force_mode == "full":
        initial_stage = "מתחילה סנכרון מלא מחדש..."
    elif force_mode == "rebuild":
        initial_stage = "מתחילה בנייה מחדש של הפלטים..."
    else:
        initial_stage = "מתחילה סנכרון..."

    reporter = StatusReporter()
    reporter.update(
        state="running",
        scan_only=scan_only,
        target_lecture=target_lecture,
        force_mode=force_mode,
        stage=initial_stage,
        message="מתחברת ל-Google Drive ובודקת את תיקיית הקורס...",
        progress=2,
    )

    try:
        raw_root_folder = os.getenv("DRIVE_ROOT_FOLDER_ID", "").strip()
        gemini_api_key = os.getenv("GEMINI_API_KEY", "").strip()

        root_folder_id = extract_drive_folder_id(raw_root_folder)
        if not scan_only and not gemini_api_key:
            raise ValueError("חסר GEMINI_API_KEY.")

        service = get_drive_service()
        course_name = verify_root_folder(service, root_folder_id)
        root_folder_url = f"https://drive.google.com/drive/folders/{root_folder_id}"

        output_folder_id = get_or_create_folder(service, root_folder_id, OUTPUT_FOLDER_NAME)
        output_folder_url = f"https://drive.google.com/drive/folders/{output_folder_id}"
        state_folder_id = get_or_create_folder(service, root_folder_id, STATE_FOLDER_NAME)
        state, state_file_id = load_state(service, state_folder_id)

        reporter.update(
            course_name=course_name,
            root_folder_id=root_folder_id,
            root_folder_url=root_folder_url,
            output_folder_url=output_folder_url,
            stage="סורקת את תיקיות ההרצאה...",
            message=f"בודקת אילו שיעורים קיימים ב-{course_name}...",
            progress=5,
        )

        active_output_ids = {f["id"] for f in list_children(service, output_folder_id)}
        active_state_ids = {f["id"] for f in list_children(service, state_folder_id)}

        all_lecture_folders = [
            f
            for f in list_children(service, root_folder_id, only_folders=True)
            if not f["name"].startswith("_")
        ]
        all_lecture_folders.sort(key=lambda x: natural_sort_key(x["name"]))

        available_lectures: list[dict] = []
        prefetched_files: dict[str, list[dict]] = {}
        prefetched_seen_ids: dict[str, set[str]] = {}
        for folder in all_lecture_folders:
            info, files_list, seen_ids = inspect_lecture_sync_status(
                service,
                folder,
                state,
                active_output_ids=active_output_ids,
                active_state_ids=active_state_ids,
            )
            available_lectures.append(info)
            prefetched_files[folder["id"]] = files_list
            prefetched_seen_ids[folder["id"]] = seen_ids

        lecture_info_by_id = {item["id"]: item for item in available_lectures}
        pending_count = sum(1 for item in available_lectures if item["needs_sync"])

        if scan_only:
            if not available_lectures:
                scan_msg = "לא נמצאו תיקיות שיעור בתיקיית הקורס."
            elif pending_count == 0:
                scan_msg = f"נמצאו {len(available_lectures)} שיעורים — הכל מעודכן."
            elif pending_count == 1:
                scan_msg = f"נמצאו {len(available_lectures)} שיעורים — שיעור אחד ממתין לעדכון."
            else:
                scan_msg = f"נמצאו {len(available_lectures)} שיעורים — {pending_count} ממתינים לעדכון."

            reporter.update(
                state="success",
                scan_only=True,
                stage="רשימת השיעורים עודכנה",
                current_lecture="",
                current_file="",
                available_lectures=available_lectures,
                completed_lectures=len(available_lectures),
                total_lectures=len(available_lectures),
                updated_lectures=0,
                progress=100,
                message=scan_msg,
            )
            log.info("סריקת רשימת שיעורים הושלמה. %s", scan_msg)
            return

        if target_lecture:
            wanted = [x.strip() for x in target_lecture.split(",") if x.strip()]
            wanted_lower = {w.lower() for w in wanted}
            exact_matches = [
                f
                for f in all_lecture_folders
                if f["id"] in wanted or f["name"].strip().lower() in wanted_lower
            ]
            if exact_matches:
                lecture_folders = exact_matches
            else:
                lecture_folders = [
                    f
                    for f in all_lecture_folders
                    if any(w in f["name"].lower() for w in wanted_lower)
                ]
            if not lecture_folders:
                raise ValueError(f"לא נמצא שיעור התואם לבחירה: {target_lecture}")
            log.info(
                "סנכרון ממוקד לפי בחירה (%s): %s",
                target_lecture,
                ", ".join(f["name"] for f in lecture_folders),
            )
        else:
            lecture_folders = all_lecture_folders

        client = genai.Client(api_key=gemini_api_key, http_options=types.HttpOptions(api_version="v1beta"))
        on_wait = lambda wait_msg: reporter.update(message=wait_msg)

        available_models = list_available_text_models(client)
        flash_runner = GeminiRunner(
            client,
            rank_candidate_models(
                available_models,
                preferred=GEMINI_MODEL,
                allow_pro=False,
            ),
            label="כללי",
            status_callback=on_wait,
        )
        handwriting_runner = GeminiRunner(
            client,
            rank_candidate_models(
                available_models,
                preferred=GEMINI_HANDWRITING_MODEL,
                allow_pro=True,
            ),
            label="כתב יד",
            status_callback=on_wait,
        )

        total_lectures = len(lecture_folders)
        updated_lectures = 0
        fallback_files: list[str] = []
        log.info(
            "קורס: %s | נבחרו %d תיקיות הרצאה לעיבוד | force_mode=%s | GEMINI_MODEL=%s.",
            course_name,
            total_lectures,
            force_mode,
            GEMINI_MODEL,
        )

        def calc_progress(lec_idx: int, frac: float = 0.0) -> int:
            if total_lectures == 0:
                return 99
            return min(99, max(5, int(((lec_idx + frac) / total_lectures) * 100)))

        reporter.update(
            available_lectures=available_lectures,
            total_lectures=total_lectures,
            completed_lectures=0,
            stage=(
                f"מתחילה סנכרון עבור {lecture_folders[0]['name']}"
                if target_lecture and total_lectures == 1
                else f"נמצאו {total_lectures} תיקיות הרצאה"
            ),
            message="",
            progress=calc_progress(0, 0.0),
        )

        for lec_idx, folder in enumerate(lecture_folders):
            folder_id = folder["id"]
            folder_name = folder["name"]
            doc_title = format_doc_title(folder_name)
            maxstudy_pdf_name = f"{MAXSTUDY_PDF_PREFIX}{doc_title}.pdf"

            reporter.update(
                current_lecture=folder_name,
                current_file="",
                completed_lectures=lec_idx,
                stage="בודקת שינויים בהרצאה...",
                message="",
                progress=calc_progress(lec_idx, 0.05),
            )

            folder_state = state["folders"].setdefault(
                folder_id,
                {
                    "doc_id": None,
                    "maxstudy_pdf_id": None,
                    "doc_title": doc_title,
                    "output_schema_version": 0,
                    "files": {},
                },
            )
            folder_state["doc_title"] = doc_title

            seen_ids = prefetched_seen_ids.get(folder_id)
            current_files = prefetched_files.get(folder_id)
            if current_files is None or seen_ids is None:
                seen_ids = set()
                excluded_ids = set()
                if folder_state.get("maxstudy_pdf_id"):
                    excluded_ids.add(folder_state["maxstudy_pdf_id"])
                current_files = list_lecture_files_recursive(
                    service, folder_id, excluded_ids=excluded_ids, seen_ids=seen_ids
                )

            # וידוא שקובצי הפלט השמורים ב-state עדיין קיימים ואינם באשפה
            if folder_state.get("doc_id") and folder_state["doc_id"] not in active_output_ids:
                log.warning(
                    "[%s] מסמך ה-Google Doc הקודם ל-NotebookLM נמחק או באשפה — ייווצר מסמך חדש.",
                    folder_name,
                )
                folder_state["doc_id"] = None

            if folder_state.get("maxstudy_pdf_id") and folder_state["maxstudy_pdf_id"] not in seen_ids:
                log.warning(
                    "[%s] קובץ ה-PDF הקודם ל-MaxStudy נמחק או באשפה — ייווצר קובץ חדש.",
                    folder_name,
                )
                folder_state["maxstudy_pdf_id"] = None

            current_ids = {f["id"] for f in current_files}
            cached_files = folder_state["files"]

            folder_changed = folder_state.get("output_schema_version") != OUTPUT_SCHEMA_VERSION

            if force_mode == "full":
                log.info("[%s] אכיפת סנכרון מלא מחדש (כולל פענוח ו-OCR מחדש לכל קובצי השיעור).", folder_name)
                folder_changed = True
            elif force_mode == "rebuild":
                log.info("[%s] אכיפת בנייה מחדש של קובצי הפלט (Google Doc ו-PDF) מתוך המטמון.", folder_name)
                folder_changed = True

            # הסרת קבצים שנמחקו או הוחרגו (כולל סיכומי MaxStudy)
            for old_id in list(cached_files.keys()):
                if old_id not in current_ids:
                    log.info("[%s] קובץ הוסר מהפלט: %s", folder_name, cached_files[old_id]["name"])
                    del cached_files[old_id]
                    folder_changed = True

            # עיבוד קבצים חדשים, שהשתנו, שנוצרו בגרסת עיבוד ישנה, או במצב אכיפה מלאה (full)
            num_files = max(1, len(current_files))
            for f_idx, f in enumerate(current_files):
                fid = f["id"]
                sig = f.get("md5Checksum") or f.get("modifiedTime")
                prev = cached_files.get(fid)
                category = classify_file(f["display_path"], f["mimeType"])
                from_maxstudy = is_maxstudy_source(f["display_path"])
                cache_id = prev.get("cache_file_id") if prev else None
                cache_active = bool(cache_id and cache_id in active_state_ids)

                if (
                    force_mode != "full"
                    and prev
                    and prev.get("signature") == sig
                    and cache_active
                    and prev.get("category") == category
                    and prev.get("is_maxstudy") == from_maxstudy
                    and prev.get("extraction_version") == EXTRACTION_VERSION
                ):
                    prev["file_id"] = fid
                    prev["mime_type"] = f["mimeType"]
                    continue

                short_file_name = Path(f["display_path"]).name
                file_base_frac = 0.1 + 0.6 * (f_idx / num_files)
                file_span_frac = 0.6 / num_files

                reporter.update(
                    current_lecture=folder_name,
                    current_file=short_file_name,
                    stage="מפענחת קובץ...",
                    message="",
                    progress=calc_progress(lec_idx, file_base_frac),
                )

                def on_page_progress(start_p: int, end_p: int, total_p: int, unit: str) -> None:
                    page_ratio = (start_p - 1) / max(1, total_p)
                    range_txt = f"{start_p}-{end_p}" if start_p != end_p else f"{start_p}"
                    reporter.update(
                        current_lecture=folder_name,
                        current_file=f"{short_file_name} ({unit} {range_txt} מתוך {total_p})",
                        stage="מפענחת קובץ...",
                        progress=calc_progress(lec_idx, file_base_frac + file_span_frac * page_ratio),
                    )

                flash_runner.reset_file_tracking()
                handwriting_runner.reset_file_tracking()

                log.info("[%s] מעבד קובץ: %s", folder_name, f["display_path"])
                extracted, extra_meta = extract_file_content(
                    service,
                    flash_runner,
                    handwriting_runner,
                    f,
                    category,
                    progress_callback=on_page_progress,
                    state_folder_id=state_folder_id,
                )
                if extracted is None:
                    continue

                models_used = list(
                    dict.fromkeys(
                        flash_runner.file_models_used + handwriting_runner.file_models_used
                    )
                )
                used_fallback = (
                    flash_runner.file_used_fallback or handwriting_runner.file_used_fallback
                )
                if used_fallback:
                    fallback_files.append(f"{folder_name} / {short_file_name} ({', '.join(models_used)})")

                # אחרי OCR ארוך מול Gemini, מנקים חיבורי keep-alive ישנים מול Drive לפני השמירה
                _reset_drive_connections(service)
                cache_file_id = upsert_text_file(
                    service,
                    state_folder_id,
                    f"{fid}.md",
                    extracted,
                    cache_id if cache_active else None,
                )
                active_state_ids.add(cache_file_id)
                entry_data = {
                    "file_id": fid,
                    "mime_type": f["mimeType"],
                    "name": f["display_path"],
                    "signature": sig,
                    "category": category,
                    "is_maxstudy": from_maxstudy,
                    "cache_file_id": cache_file_id,
                    "extraction_version": EXTRACTION_VERSION,
                    "models_used": models_used,
                    "used_fallback": used_fallback,
                }
                entry_data.update(extra_meta)
                cached_files[fid] = entry_data
                folder_changed = True
                state_file_id = save_state(service, state_folder_id, state, state_file_id)

            if not cached_files:
                log.info("[%s] אין קבצים נתמכים בתיקייה, מדלג.", folder_name)
                if folder_id in lecture_info_by_id:
                    lecture_info_by_id[folder_id]["needs_sync"] = False
                reporter.update(
                    available_lectures=available_lectures,
                    completed_lectures=lec_idx + 1,
                    progress=calc_progress(lec_idx + 1, 0.0),
                )
                continue

            all_entries = list(cached_files.values())
            non_maxstudy_entries = [e for e in all_entries if not e.get("is_maxstudy", False)]
            non_maxstudy_slides = [
                e
                for e in non_maxstudy_entries
                if e.get("category") == "slides"
                and e.get("mime_type") in ("application/pdf", GSLIDES_MIME)
            ]

            # ב-MaxStudy: אם למצגת יש טקסט Selectable מקורי, מצרפים רק את המצגת המקורית בלי תיאור טקסט כפול
            ms_text_entries = [
                e
                for e in non_maxstudy_entries
                if not (
                    e.get("category") == "slides"
                    and e.get("mime_type") in ("application/pdf", GSLIDES_MIME)
                    and e.get("has_selectable_text", False)
                )
            ]

            needs_nlm = folder_changed or not folder_state.get("doc_id")
            needs_maxstudy = bool(non_maxstudy_entries) and (
                folder_changed or not folder_state.get("maxstudy_pdf_id")
            )

            if not needs_nlm and not needs_maxstudy:
                log.info("[%s] ללא שינויים — שני הפלטים מעודכנים.", folder_name)
                if folder_id in lecture_info_by_id:
                    lecture_info_by_id[folder_id]["needs_sync"] = False
                    lecture_info_by_id[folder_id]["synced"] = True
                reporter.update(
                    available_lectures=available_lectures,
                    completed_lectures=lec_idx + 1,
                    progress=calc_progress(lec_idx + 1, 0.0),
                )
                continue

            # 1. בניית/עדכון מסמך ה-Google Doc עבור NotebookLM (כל המקורות מלבד סיכומי MaxStudy)
            if needs_nlm:
                reporter.update(
                    current_lecture=folder_name,
                    current_file=f"{doc_title} (Google Doc)",
                    stage="בונה Google Doc ל-NotebookLM...",
                    message="",
                    progress=calc_progress(lec_idx, 0.78),
                )
                log.info("[%s] בונה/מעדכן Google Doc ל-NotebookLM: %s", folder_name, doc_title)
                nlm_sections = group_entries_by_section(service, all_entries)
                nlm_html = build_lecture_html(doc_title, nlm_sections, NLM_SECTION_ORDER)
                doc_id = upsert_google_doc_from_html(
                    service,
                    output_folder_id,
                    doc_title,
                    nlm_html,
                    folder_state.get("doc_id"),
                )
                folder_state["doc_id"] = doc_id
                active_output_ids.add(doc_id)

            # 2. בניית/עדכון ה-PDF עבור MaxStudy (ללא קובצי MaxStudy + מיזוג המצגת המקורית)
            if needs_maxstudy:
                reporter.update(
                    current_lecture=folder_name,
                    current_file=maxstudy_pdf_name,
                    stage="בונה PDF ל-MaxStudy...",
                    message="",
                    progress=calc_progress(lec_idx, 0.90),
                )
                log.info(
                    "[%s] בונה/מעדכן PDF ל-MaxStudy (ללא קובצי MaxStudy + מיזוג המצגת המקורית): %s",
                    folder_name,
                    maxstudy_pdf_name,
                )
                ms_sections = group_entries_by_section(service, ms_text_entries)
                ms_html = build_lecture_html(
                    doc_title,
                    ms_sections,
                    MAXSTUDY_SECTION_ORDER,
                    attached_graphical_slides=[e["name"] for e in non_maxstudy_slides],
                )
                base_pdf_bytes = html_to_selectable_pdf_via_drive(service, state_folder_id, ms_html)
                final_pdf_bytes = merge_graphical_slides_into_pdf(
                    service, base_pdf_bytes, non_maxstudy_slides
                )
                pdf_id = upsert_bytes_file(
                    service,
                    folder_id,
                    maxstudy_pdf_name,
                    final_pdf_bytes,
                    "application/pdf",
                    folder_state.get("maxstudy_pdf_id"),
                )
                folder_state["maxstudy_pdf_id"] = pdf_id
            elif not non_maxstudy_entries:
                log.info("[%s] אין מקורות שאינם מ-MaxStudy — מדלג על יצירת PDF ל-MaxStudy.", folder_name)

            folder_state["output_schema_version"] = OUTPUT_SCHEMA_VERSION
            state_file_id = save_state(service, state_folder_id, state, state_file_id)
            updated_lectures += 1
            log.info("[%s] הושלם בהצלחה!", folder_name)

            if folder_id in lecture_info_by_id:
                lecture_info_by_id[folder_id]["needs_sync"] = False
                lecture_info_by_id[folder_id]["synced"] = True

            reporter.update(
                available_lectures=available_lectures,
                completed_lectures=lec_idx + 1,
                updated_lectures=updated_lectures,
                progress=calc_progress(lec_idx + 1, 0.0),
            )

        if total_lectures == 0:
            summary_msg = "לא נמצאו תיקיות הרצאה לסנכרון בתיקייה הראשית."
        elif target_lecture and total_lectures == 1:
            chosen_name = lecture_folders[0]["name"]
            if updated_lectures == 0:
                summary_msg = f"השיעור '{chosen_name}' כבר מעודכן — לא נמצאו שינויים."
            elif force_mode == "rebuild":
                summary_msg = f"הפלטים עבור '{chosen_name}' נבנו מחדש בהצלחה."
            elif force_mode == "full":
                summary_msg = f"השיעור '{chosen_name}' סונכרן מחדש במלואו בהצלחה."
            else:
                summary_msg = f"השיעור '{chosen_name}' עודכן בהצלחה."
        elif updated_lectures == 0:
            summary_msg = "הכל כבר מעודכן — לא נמצאו קבצים חדשים או שינויים."
        elif force_mode == "rebuild":
            summary_msg = (
                "הפלטים נבנו מחדש בהצלחה עבור הרצאה אחת."
                if updated_lectures == 1
                else f"הפלטים נבנו מחדש בהצלחה עבור {updated_lectures} הרצאות."
            )
        elif force_mode == "full":
            summary_msg = (
                "הסנכרון המלא מחדש הסתיים בהצלחה — הרצאה אחת."
                if updated_lectures == 1
                else f"הסנכרון המלא מחדש הסתיים בהצלחה — {updated_lectures} הרצאות."
            )
        elif updated_lectures == 1:
            summary_msg = "הסנכרון הסתיים בהצלחה — עודכנה הרצאה אחת."
        else:
            summary_msg = f"הסנכרון הסתיים בהצלחה — עודכנו {updated_lectures} הרצאות."

        if fallback_files:
            if len(fallback_files) == 1:
                summary_msg += " (קובץ אחד עובד באמצעות מודל איכותי חלופי עקב עומס זמני)."
            else:
                summary_msg += f" ({len(fallback_files)} קבצים עובדו באמצעות מודל איכותי חלופי עקב עומס זמני)."
            log.info("קבצים שעובדו במודל איכותי חלופי: %s", "; ".join(fallback_files))

        reporter.update(
            state="success",
            scan_only=False,
            force_mode=force_mode,
            stage="הסנכרון הסתיים בהצלחה",
            current_lecture="",
            current_file="",
            available_lectures=available_lectures,
            completed_lectures=total_lectures,
            total_lectures=total_lectures,
            updated_lectures=updated_lectures,
            fallback_used=bool(fallback_files),
            fallback_files=fallback_files,
            progress=100,
            message=summary_msg,
        )
        log.info("הסנכרון הסתיים. %s", summary_msg)

    except Exception as exc:
        log.exception("הסנכרון נכשל: %s", exc)
        reporter.update(
            state="error",
            stage="שגיאה בסנכרון",
            message=str(exc),
        )
        raise


if __name__ == "__main__":
    run_sync()