import html
import json
import logging
import os
import re
import shutil
import subprocess
import tempfile
import threading
import time
import uuid
from io import BytesIO
from copy import deepcopy
from datetime import datetime, timedelta
from logging.handlers import RotatingFileHandler
from zoneinfo import ZoneInfo

import google.generativeai as genai
import pypdf
import telebot
from docx import Document as DocxDocument
from docx.enum.text import WD_BREAK
from docx.oxml.ns import qn
from google.api_core import exceptions as google_exceptions
from google.generativeai.types import HarmBlockThreshold, HarmCategory
from telebot.types import (
    KeyboardButton,
    ReplyKeyboardMarkup,
)

try:
    import pytesseract
    from pdf2image import convert_from_path
except Exception:
    pytesseract = None
    convert_from_path = None


# --- Logging ---
LOG_FORMAT = "%(asctime)s - %(name)s - %(levelname)s - %(message)s"
logging.basicConfig(level=logging.INFO, format=LOG_FORMAT)
_log_formatter = logging.Formatter(LOG_FORMAT)
main_logger = logging.getLogger("translate_bot")
main_logger.setLevel(logging.INFO)

_bot_log_handler = RotatingFileHandler("bot.log", maxBytes=5 * 1024 * 1024, backupCount=2, encoding="utf-8")
_bot_log_handler.setLevel(logging.INFO)
_bot_log_handler.setFormatter(_log_formatter)
main_logger.addHandler(_bot_log_handler)

_err_log_handler = RotatingFileHandler("errors.log", maxBytes=5 * 1024 * 1024, backupCount=2, encoding="utf-8")
_err_log_handler.setLevel(logging.ERROR)
_err_log_handler.setFormatter(_log_formatter)
main_logger.addHandler(_err_log_handler)


def load_kv_config(path: str) -> dict:
    data = {}
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line and "=" in line:
                key, value = line.split("=", 1)
                data[key] = value
    return data


def load_gemini_api_keys(cfg: dict) -> list[str]:
    keys: list[str] = []
    for i in range(1, 11):
        k = f"GOOGLE_API_KEY_{i:02d}"
        v = (cfg.get(k) or "").strip()
        if v:
            keys.append(v)
    legacy = (cfg.get("GOOGLE_API_KEY") or "").strip()
    if legacy and legacy not in keys:
        keys.insert(0, legacy)
    # de-dupe preserving order
    out = []
    seen = set()
    for k in keys:
        if k not in seen:
            out.append(k)
            seen.add(k)
    return out


def load_whitelist_config(file_path: str = "whitelist_config.txt"):
    admin_id = None
    whitelist_ids = set()
    try:
        cfg = load_kv_config(file_path)
        admin_raw = cfg.get("ADMIN_ID")
        if admin_raw and admin_raw.isdigit():
            admin_id = int(admin_raw)
        for uid in cfg.get("WHITELIST_IDS", "").split(","):
            uid = uid.strip()
            if uid.isdigit():
                whitelist_ids.add(int(uid))
    except FileNotFoundError:
        main_logger.warning("whitelist_config.txt not found; bot works without whitelist.")
    return admin_id, whitelist_ids


config = load_kv_config("config.txt")
GEMINI_API_KEYS = load_gemini_api_keys(config)
telegram_bot_token = config.get("TELEGRAM_BOT_TOKEN")
# Optional override: GEMINI_MODEL=models/gemini-3-flash-preview
GEMINI_MODEL_NAME = (config.get("GEMINI_MODEL") or "models/gemini-3-flash-preview").strip()

if not GEMINI_API_KEYS or not telegram_bot_token:
    raise SystemExit("GOOGLE_API_KEY_01..10 (or GOOGLE_API_KEY) and TELEGRAM_BOT_TOKEN must be set in config.txt")

bot = telebot.TeleBot(telegram_bot_token)
admin_id, whitelist_users = load_whitelist_config()

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DOWNLOAD_DIR = os.path.join(BASE_DIR, "Download")
MKDTEMP_DIR = os.path.join(BASE_DIR, "MkdTemp")
READY_DIR = os.path.join(BASE_DIR, "Ready")
for d in (DOWNLOAD_DIR, MKDTEMP_DIR, READY_DIR):
    os.makedirs(d, exist_ok=True)

FILESTORE_TZ = (config.get("FILESTORE_TZ") or "Europe/Moscow").strip()
FILESTORE_CLEANUP_HOUR = int((config.get("FILESTORE_CLEANUP_HOUR") or "3").strip())  # local hour 0-23
FILESTORE_RETENTION_DAYS = int((config.get("FILESTORE_RETENTION_DAYS") or "7").strip())
# READY artifact deletion policy:
# - on_success: delete Ready artifacts immediately after successful Telegram delivery
# - keep: never delete Ready artifacts from delivery path (only retention cleanup)
READY_DELETE_MODE = (config.get("READY_DELETE_MODE") or "on_success").strip().lower()

MAX_PDF_SIZE_MB = 20
MAX_PDF_SIZE_BYTES = MAX_PDF_SIZE_MB * 1024 * 1024
MAX_DOC_SIZE_MB = 20
MAX_DOC_SIZE_BYTES = MAX_DOC_SIZE_MB * 1024 * 1024
MAX_PHOTO_SIZE_MB = 20
MAX_PHOTO_SIZE_BYTES = MAX_PHOTO_SIZE_MB * 1024 * 1024
USER_DATA_FILE = "user_translate_settings.json"
DEFAULT_TARGET_LANG = "EN"
BTN_TEXT_RU = "Перевод на RU"
BTN_TEXT_EN = "Перевод на ENG"
BTN_TEXT_OTHER = "Перевод на Другие"
BTN_PDF = "Перевод PDF"
BTN_PHOTO = "Перевод фото"
BTN_WORD = "Перевод Word (RU/ENG/Другие)"
BTN_WORD_COLUMN = "Перевод в соседнем столбце"
BTN_WORD_END = "Перевод в конце документа"
BTN_RU = "RU"
BTN_ENG = "ENG"
BTN_OTHER = "Другие"
BTN_BACK = "Назад"
BTN_CANCEL = "Отмена"

# Word placement: user chooses via buttons (see get_word_mode_keyboard).
WORD_MODE_TABLE = "table"
WORD_MODE_APPEND = "append"

# Telegram chat message length limit (UTF-16 code units in API; we stay under in UTF-8 bytes/chars).
TELEGRAM_MAX_MESSAGE_LENGTH = 4096

BASE_SYSTEM_PROMPT = (
    "Ты профессиональный переводчик. "
    "Переводи точно, естественно и без потери смысла. "
    "Не используй markdown, форматирование, списки, комментарии, пояснения. "
    "Возвращай только перевод."
)

GLOBAL_SAFETY_SETTINGS = {
    HarmCategory.HARM_CATEGORY_HARASSMENT: HarmBlockThreshold.BLOCK_NONE,
    HarmCategory.HARM_CATEGORY_HATE_SPEECH: HarmBlockThreshold.BLOCK_NONE,
    HarmCategory.HARM_CATEGORY_SEXUALLY_EXPLICIT: HarmBlockThreshold.BLOCK_NONE,
    HarmCategory.HARM_CATEGORY_DANGEROUS_CONTENT: HarmBlockThreshold.BLOCK_NONE,
}
GLOBAL_GENERATION_CONFIG = {"temperature": 0.2, "top_p": 0.9, "top_k": 32}

USER_SETTINGS = {}
USER_STATES = {}

# Word batch translation: chunk input to stay within practical model limits.
# This is a conservative *character* budget (not tokens). Tune if needed.
WORD_CHUNK_MAX_INPUT_CHARS = 120_000
WORD_CHUNK_PROMPT_OVERHEAD_CHARS = 8000

# Free-tier friendly pacing: max ~5 Gemini calls per minute across the whole process.
GEMINI_MIN_INTERVAL_SEC = 12.1
_GEMINI_LAST_CALL_MONO = 0.0
_GEMINI_RATE_LOCK = threading.Lock()

_GEMINI_KEY_INDEX = 0
_GEMINI_KEY_LOCK = threading.Lock()


class GeminiKeyPool:
    def __init__(self, keys: list[str]):
        self.keys = keys

    def current_key(self) -> str:
        global _GEMINI_KEY_INDEX
        with _GEMINI_KEY_LOCK:
            return self.keys[_GEMINI_KEY_INDEX % len(self.keys)]

    def advance(self) -> str:
        """Round-robin to the next key and return it."""
        global _GEMINI_KEY_INDEX
        with _GEMINI_KEY_LOCK:
            _GEMINI_KEY_INDEX += 1
            return self.keys[_GEMINI_KEY_INDEX % len(self.keys)]

    def configure_next_for_new_request(self) -> str:
        """
        For each new Gemini request, move to the next key in the ring: ... -> 10 -> 1 -> ...
        """
        return self.advance()


GEMINI_KEY_POOL = GeminiKeyPool(GEMINI_API_KEYS)


def _configure_gemini(api_key: str):
    genai.configure(api_key=api_key)


def _safe_unlink(path: str):
    try:
        if path and os.path.exists(path):
            os.remove(path)
    except Exception:
        pass


def _safe_rmtree(path: str):
    try:
        if path and os.path.isdir(path):
            shutil.rmtree(path, ignore_errors=True)
    except Exception:
        pass


def _maybe_delete_ready_artifact(path: str, success: bool):
    if not path:
        return
    if READY_DELETE_MODE not in ("on_success", "success", "1", "true", "yes"):
        return
    if not success:
        return
    try:
        if os.path.exists(path):
            os.remove(path)
    except Exception:
        pass


def cleanup_filestores():
    """Deletes old files from Download/MkdTemp/Ready based on retention."""
    cutoff = datetime.now(tz=ZoneInfo("UTC")) - timedelta(days=FILESTORE_RETENTION_DAYS)
    removed = 0
    for root in (DOWNLOAD_DIR, MKDTEMP_DIR, READY_DIR):
        for dirpath, dirnames, filenames in os.walk(root, topdown=False):
            for name in filenames:
                fp = os.path.join(dirpath, name)
                try:
                    mtime = datetime.fromtimestamp(os.path.getmtime(fp), tz=ZoneInfo("UTC"))
                    if mtime < cutoff:
                        os.remove(fp)
                        removed += 1
                except Exception:
                    continue
    main_logger.info(f"Filestore cleanup done. Removed files: {removed}")


def _seconds_until_next_local_hour(tz_name: str, hour: int) -> float:
    tz = ZoneInfo(tz_name)
    now = datetime.now(tz=tz)
    target = now.replace(hour=hour, minute=0, second=0, microsecond=0)
    if target <= now:
        target = target + timedelta(days=1)
    return max(1.0, (target - now).total_seconds())


def filestore_cleanup_loop():
    while True:
        try:
            sleep_s = _seconds_until_next_local_hour(FILESTORE_TZ, FILESTORE_CLEANUP_HOUR)
            time.sleep(sleep_s)
            cleanup_filestores()
        except Exception as e:
            main_logger.error(f"Filestore cleanup loop error: {e}", exc_info=True)
            time.sleep(60)


threading.Thread(target=filestore_cleanup_loop, daemon=True).start()


def load_json(path: str):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_json(path: str, data: dict):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


USER_SETTINGS = load_json(USER_DATA_FILE)


def is_user_allowed(user_id: int) -> bool:
    if admin_id is None and not whitelist_users:
        return True
    return user_id == admin_id or user_id in whitelist_users


def get_target_language(user_id: int) -> str:
    return USER_SETTINGS.get(str(user_id), {}).get("target_lang", DEFAULT_TARGET_LANG)


def set_target_language(user_id: int, language: str):
    key = str(user_id)
    if key not in USER_SETTINGS:
        USER_SETTINGS[key] = {}
    USER_SETTINGS[key]["target_lang"] = language.strip()
    save_json(USER_DATA_FILE, USER_SETTINGS)


def normalize_target_lang(language: str) -> str:
    raw = (language or "").strip()
    upper = raw.upper()
    if upper in ("ENG", "EN", "ENGLISH"):
        return "EN"
    if upper in ("RU", "RUS", "RUSSIAN", "РУ", "РУССКИЙ"):
        return "RU"
    return raw


def set_user_state(user_id: int, state_name: str, **data):
    USER_STATES[str(user_id)] = {"state": state_name, **data}


def clear_user_state(user_id: int):
    USER_STATES.pop(str(user_id), None)


def get_user_state(user_id: int):
    return USER_STATES.get(str(user_id), {})


def get_main_keyboard() -> ReplyKeyboardMarkup:
    keyboard = ReplyKeyboardMarkup(resize_keyboard=True, one_time_keyboard=False)
    keyboard.row(KeyboardButton(BTN_TEXT_RU), KeyboardButton(BTN_TEXT_EN))
    keyboard.row(KeyboardButton(BTN_TEXT_OTHER))
    keyboard.row(KeyboardButton(BTN_PDF), KeyboardButton(BTN_WORD))
    keyboard.row(KeyboardButton(BTN_PHOTO))
    return keyboard


def get_cancel_keyboard() -> ReplyKeyboardMarkup:
    keyboard = ReplyKeyboardMarkup(resize_keyboard=True, one_time_keyboard=True)
    keyboard.row(KeyboardButton(BTN_BACK))
    return keyboard


def get_lang_keyboard() -> ReplyKeyboardMarkup:
    keyboard = ReplyKeyboardMarkup(resize_keyboard=True, one_time_keyboard=True)
    keyboard.row(KeyboardButton(BTN_RU), KeyboardButton(BTN_ENG), KeyboardButton(BTN_OTHER))
    keyboard.row(KeyboardButton(BTN_BACK))
    return keyboard


def get_word_mode_keyboard() -> ReplyKeyboardMarkup:
    keyboard = ReplyKeyboardMarkup(resize_keyboard=True, one_time_keyboard=True)
    keyboard.row(KeyboardButton(BTN_WORD_COLUMN))
    keyboard.row(KeyboardButton(BTN_WORD_END))
    keyboard.row(KeyboardButton(BTN_BACK))
    return keyboard


def detect_source_language(text: str) -> str:
    has_cyr = bool(re.search(r"[А-Яа-яЁё]", text))
    has_lat = bool(re.search(r"[A-Za-z]", text))
    if has_cyr and not has_lat:
        return "RU"
    if has_lat and not has_cyr:
        return "EN"
    return "ANY"


def escape_code_text(s: str) -> str:
    return html.escape(s or "")


def _pre_payload_len(inner: str) -> int:
    return len(f"<pre>{escape_code_text(inner)}</pre>")


def _spans_after_period(text: str) -> list[str]:
    """
    Split into spans ending right after a sentence period followed by whitespace or end of string.
    Trailing text without such a pattern stays in one final span.
    """
    if not text:
        return []
    spans: list[str] = []
    start = 0
    for m in re.finditer(r"\.(?:\s+|$)", text):
        spans.append(text[start : m.end()])
        start = m.end()
    if start < len(text):
        spans.append(text[start:])
    return [s for s in spans if s]


def _cut_point_for_oversized_chunk(rest: str) -> int:
    """
    Largest prefix of `rest` that fits into one Telegram message as HTML <pre>,
    preferring to cut after the last '. ' / '.\\n' / '.' at end inside that prefix,
    else after the last whitespace, else at the binary-search boundary (rare: one long token).
    """
    lo, hi = 1, len(rest)
    best = 1
    while lo <= hi:
        mid = (lo + hi) // 2
        if _pre_payload_len(rest[:mid]) <= TELEGRAM_MAX_MESSAGE_LENGTH:
            best = mid
            lo = mid + 1
        else:
            hi = mid - 1
    window = rest[:best]
    cut = -1
    for m in re.finditer(r"\.(?:\s+|$)", window):
        cut = m.end()
    if cut > 0:
        return cut
    sp = max(window.rfind(" "), window.rfind("\n"), window.rfind("\t"))
    if sp > 0:
        return sp + 1
    return best


def _split_oversized_segment(segment: str) -> list[str]:
    out: list[str] = []
    rest = segment
    safety = 0
    while rest:
        safety += 1
        if safety > 50000:
            raise ValueError("Translation chunking: too many splits (unexpected).")
        if _pre_payload_len(rest) <= TELEGRAM_MAX_MESSAGE_LENGTH:
            out.append(rest)
            break
        cut = _cut_point_for_oversized_chunk(rest)
        if cut <= 0:
            cut = 1
        piece = rest[:cut]
        out.append(piece)
        rest = rest[cut:]
    return out


def _build_pre_message_chunks(translation_text: str) -> list[str]:
    spans = _spans_after_period(translation_text)
    if not spans:
        return [translation_text] if translation_text else [""]
    chunks: list[str] = []
    buf: list[str] = []

    def flush_buf():
        if buf:
            chunks.append("".join(buf))
            buf.clear()

    for span in spans:
        candidate = "".join(buf + [span])
        if _pre_payload_len(candidate) <= TELEGRAM_MAX_MESSAGE_LENGTH:
            buf.append(span)
            continue
        flush_buf()
        if _pre_payload_len(span) <= TELEGRAM_MAX_MESSAGE_LENGTH:
            buf.append(span)
        else:
            chunks.extend(_split_oversized_segment(span))
    flush_buf()
    return chunks


def _maybe_send_translation_txt_file(message, translation_text: str, *, multipart: bool):
    if not multipart or not translation_text:
        return
    raw = translation_text.encode("utf-8")
    doc = BytesIO(raw)
    doc.name = "translation.txt"
    bot.send_document(
        message.chat.id,
        doc,
        visible_file_name="translation.txt",
        caption="📎 Полный текст во вложении (все части подряд): откройте файл и скопируйте целиком.",
    )


def send_translation_as_code(message, translation_text: str):
    """
    Sends translation in HTML <pre> blocks (Telegram header «копировать» on the block).
    Long output is split across several messages under 4096 chars, packing whole sentences
    where possible and cutting after '.' + whitespace; oversized pieces fall back to spaces.
    """
    chunks = _build_pre_message_chunks(translation_text or "")
    multipart = len(chunks) > 1
    for i, chunk in enumerate(chunks):
        payload = f"<pre>{escape_code_text(chunk)}</pre>"
        reply_markup = get_main_keyboard() if i == len(chunks) - 1 else None
        if i == 0:
            bot.reply_to(message, payload, parse_mode="HTML", reply_markup=reply_markup)
        else:
            bot.send_message(message.chat.id, payload, parse_mode="HTML", reply_markup=reply_markup)
    _maybe_send_translation_txt_file(message, translation_text or "", multipart=multipart)


def throttle_gemini_call():
    """
    Ensures we don't exceed ~5 Gemini generateContent calls per minute (global, all threads).
    """
    global _GEMINI_LAST_CALL_MONO
    with _GEMINI_RATE_LOCK:
        now = time.monotonic()
        wait = GEMINI_MIN_INTERVAL_SEC - (now - _GEMINI_LAST_CALL_MONO)
        if wait > 0:
            time.sleep(wait)
        _GEMINI_LAST_CALL_MONO = time.monotonic()


def send_gemini_request_with_retries(prompt: str, max_retries: int = 3, timeout: int = 60) -> str:
    api_key = GEMINI_KEY_POOL.configure_next_for_new_request()
    _configure_gemini(api_key)

    for attempt in range(max_retries):
        try:
            throttle_gemini_call()
            model = genai.GenerativeModel(
                GEMINI_MODEL_NAME,
                safety_settings=GLOBAL_SAFETY_SETTINGS,
                generation_config=GLOBAL_GENERATION_CONFIG,
                system_instruction=BASE_SYSTEM_PROMPT,
            )
            response = model.generate_content(prompt, request_options=genai.types.RequestOptions(timeout=timeout))
            return (response.text or "").strip()
        except google_exceptions.ResourceExhausted as e:
            # Free tier often returns a suggested retry delay.
            delay = None
            m = re.search(r"Please retry in\s+([0-9]+(?:\.[0-9]+)?)s", str(e))
            if m:
                try:
                    delay = float(m.group(1))
                except ValueError:
                    delay = None
            if delay is None:
                delay = min(60.0, 2.0 * (2**attempt))
            main_logger.warning(f"Gemini quota/rate limit (attempt {attempt + 1}/{max_retries}). Sleeping {delay:.1f}s.")
            time.sleep(delay)
            if attempt < max_retries - 1:
                next_key = GEMINI_KEY_POOL.advance()
                _configure_gemini(next_key)
            if attempt == max_retries - 1:
                raise
        except (google_exceptions.ServiceUnavailable, google_exceptions.DeadlineExceeded):
            if attempt == max_retries - 1:
                raise
            time.sleep(min(30.0, 1.0 * (2**attempt)))
        except Exception:
            if attempt == max_retries - 1:
                raise
            time.sleep(min(10.0, 0.5 * (2**attempt)))
    return ""


def send_gemini_vision_request_with_retries(
    prompt: str,
    image_bytes: bytes,
    image_mime: str,
    max_retries: int = 3,
    timeout: int = 120,
) -> str:
    """
    Calls Gemini with an image payload and a text prompt. Uses the same throttling,
    key rotation, and error handling as the text-only call.
    """
    api_key = GEMINI_KEY_POOL.configure_next_for_new_request()
    _configure_gemini(api_key)

    image_part = {"mime_type": image_mime or "image/jpeg", "data": image_bytes}

    for attempt in range(max_retries):
        try:
            throttle_gemini_call()
            model = genai.GenerativeModel(
                GEMINI_MODEL_NAME,
                safety_settings=GLOBAL_SAFETY_SETTINGS,
                generation_config=GLOBAL_GENERATION_CONFIG,
                system_instruction=BASE_SYSTEM_PROMPT,
            )
            response = model.generate_content(
                [prompt, image_part],
                request_options=genai.types.RequestOptions(timeout=timeout),
            )
            return (response.text or "").strip()
        except google_exceptions.ResourceExhausted as e:
            delay = None
            m = re.search(r"Please retry in\s+([0-9]+(?:\.[0-9]+)?)s", str(e))
            if m:
                try:
                    delay = float(m.group(1))
                except ValueError:
                    delay = None
            if delay is None:
                delay = min(60.0, 2.0 * (2**attempt))
            main_logger.warning(
                f"Gemini vision quota/rate limit (attempt {attempt + 1}/{max_retries}). Sleeping {delay:.1f}s."
            )
            time.sleep(delay)
            if attempt < max_retries - 1:
                next_key = GEMINI_KEY_POOL.advance()
                _configure_gemini(next_key)
            if attempt == max_retries - 1:
                raise
        except (google_exceptions.ServiceUnavailable, google_exceptions.DeadlineExceeded):
            if attempt == max_retries - 1:
                raise
            time.sleep(min(30.0, 1.0 * (2**attempt)))
        except Exception:
            if attempt == max_retries - 1:
                raise
            time.sleep(min(10.0, 0.5 * (2**attempt)))
    return ""


def translate_image(image_bytes: bytes, image_mime: str, target_lang: str) -> str:
    prompt = (
        f"На изображении может быть текст на любом языке.\n"
        f"1. Извлеки ВЕСЬ видимый текст, сохраняя порядок чтения и переносы строк.\n"
        f"2. Переведи извлечённый текст на язык: {target_lang}.\n"
        "3. Верни ТОЛЬКО перевод, без исходного текста, без комментариев и без форматирования.\n"
        "Если на изображении нет читаемого текста — верни ровно строку: [Текст не распознан]."
    )
    translated = send_gemini_vision_request_with_retries(prompt, image_bytes, image_mime)
    return translated or "Не удалось получить перевод."


def translate_text(text: str, target_lang: str) -> str:
    source_lang = detect_source_language(text)
    prompt = (
        f"Определи язык источника как RU/EN/ANY: {source_lang}.\n"
        f"Переведи текст на язык: {target_lang}.\n"
        "Верни только перевод, без комментариев и без форматирования.\n\n"
        f"Текст:\n{text}"
    )
    translated = send_gemini_request_with_retries(prompt)
    return translated or "Не удалось получить перевод."


def translate_text_if_needed(text: str, target_lang: str) -> str:
    source_lang = detect_source_language(text)
    target_norm = normalize_target_lang(target_lang).upper()
    if source_lang in ("RU", "EN") and source_lang == target_norm:
        return text
    return translate_text(text, target_lang)


def _parse_batch_translation_json(raw: str) -> dict[str, str]:
    raw = (raw or "").strip()
    if not raw:
        return {}
    # Strip accidental fences if model disobeys instructions.
    raw = re.sub(r"^```(?:json)?\s*", "", raw, flags=re.IGNORECASE)
    raw = re.sub(r"\s*```$", "", raw)
    try:
        data = json.loads(raw)
        if isinstance(data, dict):
            return {str(k): str(v) for k, v in data.items()}
    except Exception:
        pass
    return {}


def translate_many_segments(segments: list[str], target_lang: str, max_retries: int = 6) -> list[str]:
    """
    Translates many independent segments using batched Gemini prompts.

    Word contracts are chunked by a conservative character budget, then processed **sequentially**.
    Additionally, all Gemini calls are globally throttled to stay around **5 requests/minute**.

    If the model returns invalid JSON or misses keys, we may repeat the batched request for that chunk
    a few times to repair output (still throttled).
    Returns translations in the **same order** as input (supports duplicate identical strings).
    """
    ordered = [s for s in segments if (s or "").strip()]
    if not ordered:
        return []

    target_norm = normalize_target_lang(target_lang).upper()

    # Fast path + build list of items that still need model translation (preserve duplicates by index).
    out = list(ordered)
    to_translate: list[tuple[int, str]] = []
    for idx, s in enumerate(ordered):
        src = detect_source_language(s)
        if src in ("RU", "EN") and src == target_norm:
            out[idx] = s
        else:
            to_translate.append((idx, s))

    if not to_translate:
        return out

    chunk_budget = max(5000, WORD_CHUNK_MAX_INPUT_CHARS - WORD_CHUNK_PROMPT_OVERHEAD_CHARS)

    chunks: list[list[tuple[int, str]]] = []
    cur: list[tuple[int, str]] = []
    cur_len = 0
    for idx, s in to_translate:
        marker = f"<<<{len(cur) + 1}>>>\n"
        piece_len = len(marker) + len(s) + 1  # + newline safety
        if cur and cur_len + piece_len > chunk_budget:
            chunks.append(cur)
            cur = []
            cur_len = 0
        if piece_len > chunk_budget:
            raise ValueError(
                "В документе есть слишком длинный фрагмент для одного запроса Gemini. "
                "Разбейте самый длинный абзац/ячейку на части в Word."
            )
        cur.append((idx, s))
        cur_len += piece_len
    if cur:
        chunks.append(cur)

    for chunk in chunks:
        lines = []
        for i, (_idx, s) in enumerate(chunk, start=1):
            lines.append(f"<<<{i}>>>")
            lines.append(s)
        joined = "\n".join(lines)

        prompt = (
            f"Целевой язык перевода: {target_lang}.\n"
            "Ниже список фрагментов текста (юридический договор). Каждый фрагмент начинается маркером вида <<<N>>> на отдельной строке, "
            "а следующая строка (или несколько строк до следующего маркера) — это содержимое фрагмента N.\n"
            "Переведи КАЖДЫЙ фрагмент на целевой язык, сохраняя смысл и стиль договора.\n"
            "Не объединяй фрагменты. Не добавляй комментарии.\n"
            "Верни строго один JSON-объект, где ключи — строки с номерами \"1\",\"2\",... (как в маркерах), "
            "а значения — перевод соответствующего фрагмента (строка, может содержать переносы строк).\n\n"
            f"Вход:\n{joined}"
        )

        parsed: dict[str, str] = {}
        for repair in range(3):
            extra = ""
            if repair == 1:
                extra = (
                    "\n\nВАЖНО: верни ТОЛЬКО валидный JSON-объект без ``` и без пояснений. "
                    "Ключи строго \"1\"..\"N\" как строки."
                )
            elif repair == 2:
                missing = [
                    str(i)
                    for i, (_orig_idx, _s) in enumerate(chunk, start=1)
                    if not (str(i) in parsed and (parsed.get(str(i)) or "").strip())
                ]
                extra = (
                    "\n\nВАЖНО: в прошлый раз отсутствовали ключи или были пустые значения: "
                    f"{', '.join(missing[:50])}{' ...' if len(missing) > 50 else ''}. "
                    "Верни полный JSON для ВСЕХ ключей этого чанка."
                )

            last_raw = send_gemini_request_with_retries(
                prompt + extra,
                max_retries=max_retries,
                timeout=300,
            )
            parsed = _parse_batch_translation_json(last_raw)
            if not parsed:
                continue

            ok = True
            for i in range(1, len(chunk) + 1):
                key = str(i)
                if key not in parsed or not str(parsed.get(key, "")).strip():
                    ok = False
                    break
            if ok:
                for i, (orig_idx, _s) in enumerate(chunk, start=1):
                    out[orig_idx] = str(parsed[str(i)]).strip()
                break
        else:
            raise ValueError(
                "Gemini вернул неполный/невалидный JSON для части Word-документа. "
                "Попробуйте ещё раз."
            )

    return out


def extract_text_from_pdf(file_path: str) -> str:
    text_parts = []
    with open(file_path, "rb") as f:
        reader = pypdf.PdfReader(f)
        for page in reader.pages:
            text_parts.append(page.extract_text() or "")
    return "\n".join(text_parts).strip()


def extract_text_from_pdf_ocr(file_path: str) -> str:
    if pytesseract is None or convert_from_path is None:
        return ""
    try:
        images = convert_from_path(file_path, dpi=300)
        chunks = []
        for image in images:
            chunks.append(pytesseract.image_to_string(image, lang="rus+eng"))
        return "\n".join(chunks).strip()
    except Exception as e:
        main_logger.error(f"OCR failed: {e}")
        return ""


def extract_text_from_docx(file_path: str) -> str:
    doc = DocxDocument(file_path)
    parts = [p.text for p in doc.paragraphs if p.text and p.text.strip()]
    return "\n".join(parts).strip()


def extract_text_from_doc(file_path: str) -> str:
    # Primary path: convert .doc -> .docx via LibreOffice headless, then parse as DOCX.
    soffice_path = shutil.which("soffice")
    if soffice_path:
        try:
            with tempfile.TemporaryDirectory(dir=MKDTEMP_DIR) as out_dir:
                result = subprocess.run(
                    [
                        soffice_path,
                        "--headless",
                        "--convert-to",
                        "docx",
                        "--outdir",
                        out_dir,
                        file_path,
                    ],
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    errors="ignore",
                    check=False,
                )
                if result.returncode == 0:
                    base_name = os.path.splitext(os.path.basename(file_path))[0]
                    converted_docx = os.path.join(out_dir, f"{base_name}.docx")
                    if os.path.exists(converted_docx):
                        text = extract_text_from_docx(converted_docx)
                        if text:
                            return text
                main_logger.warning("DOC conversion via soffice failed, trying antiword fallback.")
        except Exception as e:
            main_logger.warning(f"DOC conversion via soffice error: {e}")

    # Fallback path: antiword utility if present in PATH.
    antiword_path = shutil.which("antiword")
    if not antiword_path:
        return ""
    try:
        result = subprocess.run(
            [antiword_path, file_path],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore",
            check=False,
        )
        if result.returncode != 0:
            return ""
        return (result.stdout or "").strip()
    except Exception as e:
        main_logger.error(f"DOC extraction failed: {e}", exc_info=True)
        return ""


def convert_doc_to_docx_file(file_path: str):
    soffice_path = shutil.which("soffice")
    if not soffice_path:
        return None, None
    out_dir = tempfile.mkdtemp(prefix="docx_conv_", dir=MKDTEMP_DIR)
    try:
        result = subprocess.run(
            [
                soffice_path,
                "--headless",
                "--convert-to",
                "docx",
                "--outdir",
                out_dir,
                file_path,
            ],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore",
            check=False,
        )
        if result.returncode != 0:
            _safe_rmtree(out_dir)
            return None, None
        base_name = os.path.splitext(os.path.basename(file_path))[0]
        converted_docx = os.path.join(out_dir, f"{base_name}.docx")
        if os.path.exists(converted_docx):
            return converted_docx, out_dir
        _safe_rmtree(out_dir)
        return None, None
    except Exception:
        _safe_rmtree(out_dir)
        return None, None


def _cell_plain_text(cell) -> str:
    return (cell.text or "").strip()


def _cell_has_fillable_text(cell) -> bool:
    """True if the cell is non-empty after strip (already has content — do not overwrite)."""
    return bool(_cell_plain_text(cell))


def _append_cloned_paragraph(doc, src_p, translated_text: str):
    """
    Append a deep-cloned source paragraph and replace its visible text while
    preserving paragraph and run formatting as much as possible.
    """
    cloned = deepcopy(src_p._element)
    doc._body._element.append(cloned)
    translated_text = (translated_text or "").strip()
    if not translated_text:
        return
    t_nodes = cloned.findall(".//w:t", namespaces=cloned.nsmap)
    if t_nodes:
        _replace_text_in_w_p_preserving_runs(cloned, translated_text)
        return
    # Fallback for unusual paragraphs without reusable text nodes.
    first_run = src_p.runs[0] if src_p.runs else None
    new_p = doc.paragraphs[-1]
    run = new_p.add_run(translated_text)
    if first_run is None:
        return
    try:
        run.style = first_run.style
    except Exception:
        pass
    try:
        run.bold = first_run.bold
        run.italic = first_run.italic
        run.underline = first_run.underline
    except Exception:
        pass
    try:
        run.font.name = first_run.font.name
        run.font.size = first_run.font.size
        run.font.color.rgb = first_run.font.color.rgb
    except Exception:
        pass


def fill_docx_append_translation_after_pagebreak(input_docx_path: str, output_docx_path: str, target_lang: str) -> int:
    """
    After the last body paragraph, insert a page break and append translated paragraphs,
    mirroring order and paragraph formatting. Tables in the original are left unchanged.
    Returns the number of non-empty paragraphs translated.
    """
    doc = DocxDocument(input_docx_path)
    paras = list(doc.paragraphs)
    if not paras:
        doc.save(output_docx_path)
        return 0

    indices_with_text: list[int] = []
    segments: list[str] = []
    for i, p in enumerate(paras):
        t = (p.text or "").strip()
        if t:
            indices_with_text.append(i)
            segments.append(t)

    if not segments:
        doc.save(output_docx_path)
        return 0

    translations = translate_many_segments(segments, target_lang)
    if len(translations) != len(segments):
        main_logger.warning(
            "append Word: segment count mismatch (%s vs %s); zipping by min length",
            len(translations),
            len(segments),
        )
    idx_to_tr: dict[int, str] = {}
    for j, para_idx in enumerate(indices_with_text):
        if j < len(translations):
            idx_to_tr[para_idx] = (translations[j] or "").strip()

    last_p = paras[-1]
    last_p.add_run().add_break(WD_BREAK.PAGE)

    for i, src_p in enumerate(paras):
        tr = idx_to_tr.get(i, "").strip()
        _append_cloned_paragraph(doc, src_p, tr)

    doc.save(output_docx_path)
    return len([1 for t in idx_to_tr.values() if t])


def _remove_tc_body(dst_tc):
    for child in list(dst_tc):
        if child.tag != qn("w:tcPr"):
            dst_tc.remove(child)


def _clone_cell_content_from_source(dst_cell, src_cell):
    """
    Replaces dst_cell OOXML content by deep-cloning src_cell paragraphs/tables.
    This preserves paragraph formatting, tabs, numbering appearance, bold runs, etc.
    """
    dst_tc = dst_cell._tc
    src_tc = src_cell._tc

    _remove_tc_body(dst_tc)

    for child in list(src_tc):
        if child.tag == qn("w:tcPr"):
            continue
        dst_tc.append(deepcopy(child))


def _replace_text_in_w_p_preserving_runs(w_p, new_text: str):
    """
    Replace visible text in a w:p by stuffing translated text into the first w:t nodes
    and clearing the rest. Keeps run properties (w:rPr) like bold/italic as in the source.
    """
    t_nodes = w_p.findall(".//w:t", namespaces=w_p.nsmap)
    if not t_nodes:
        return
    t_nodes[0].text = new_text
    for t in t_nodes[1:]:
        t.text = ""


def _set_translated_text_while_preserving_formatting(dst_cell, src_cell, target_lang: str):
    _clone_cell_content_from_source(dst_cell, src_cell)

    src_paras = [p for p in src_cell.paragraphs]
    dst_paras = [p for p in dst_cell.paragraphs]
    if len(dst_paras) < len(src_paras):
        main_logger.warning("Cloned cell has fewer paragraphs than expected; formatting may be partial.")

    para_texts = []
    para_pairs = []
    for src_p, dst_p in zip(src_paras, dst_paras):
        src_plain = (src_p.text or "").strip()
        if not src_plain:
            continue
        para_texts.append(src_plain)
        para_pairs.append((src_p, dst_p))

    if not para_texts:
        return

    per_para_translations = translate_many_segments(para_texts, target_lang)
    for (src_p, dst_p), translated_part in zip(para_pairs, per_para_translations):
        translated_part = (translated_part or "").strip()
        if not translated_part:
            translated_part = translate_text_if_needed((src_p.text or "").strip(), target_lang).strip()
        if not translated_part:
            continue
        _replace_text_in_w_p_preserving_runs(dst_p._element, translated_part)


def fill_docx_bilingual_columns(input_docx_path: str, output_docx_path: str, target_lang: str):
    doc = DocxDocument(input_docx_path)
    jobs = []
    for table in doc.tables:
        for row in table.rows:
            cells = row.cells
            if len(cells) < 2:
                continue
            # Двухколоночная строка: обе стороны уже с текстом — считаем готовой (RU+EN и т.д.), не трогаем.
            if len(cells) == 2:
                if _cell_has_fillable_text(cells[0]) and _cell_has_fillable_text(cells[1]):
                    continue
            for idx, cell in enumerate(cells):
                cell_text = _cell_plain_text(cell)
                if not cell_text:
                    continue
                for jdx, other in enumerate(cells):
                    if idx == jdx:
                        continue
                    if _cell_has_fillable_text(other):
                        continue
                    jobs.append({"src_cell": cell, "dst_cell": other, "src_text": cell_text})

    # Один пустой приёмник в строке — только одна задача на ячейку-назначение (иначе два источника перетирают друг друга).
    jobs_dedup: list[dict] = []
    seen_dst: set[int] = set()
    for job in jobs:
        dst_id = id(job["dst_cell"])
        if dst_id in seen_dst:
            continue
        seen_dst.add(dst_id)
        jobs_dedup.append(job)
    jobs = jobs_dedup

    if not jobs:
        doc.save(output_docx_path)
        return 0

    translated_cells = 0
    for job in jobs:
        dst_cell = job["dst_cell"]
        src_cell = job["src_cell"]
        # Повторная проверка: целевая ячейка уже заполнена — не перезаписываем (в т.ч. после других правок в документе).
        if _cell_has_fillable_text(dst_cell):
            continue
        before = _cell_plain_text(dst_cell)
        _set_translated_text_while_preserving_formatting(dst_cell, src_cell, target_lang)
        after = _cell_plain_text(dst_cell)
        if after and after != before:
            translated_cells += 1

    doc.save(output_docx_path)
    return translated_cells


def extract_text_from_document(file_path: str, extension: str):
    ext = extension.lower()
    if ext == ".pdf":
        text = extract_text_from_pdf(file_path)
        if len(text) < 50:
            ocr_text = extract_text_from_pdf_ocr(file_path)
            if ocr_text:
                return ocr_text, "pdf_ocr"
        return text, "pdf_text"
    if ext == ".docx":
        return extract_text_from_docx(file_path), "docx"
    if ext == ".doc":
        return extract_text_from_doc(file_path), "doc"
    return "", "unknown"


def is_allowed_document_mime(extension: str, mime_type: str | None) -> bool:
    ext = extension.lower()
    mime = (mime_type or "").lower().strip()

    allowed = {
        ".pdf": {"application/pdf"},
        ".doc": {"application/msword"},
        ".docx": {
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        },
    }
    if ext not in allowed:
        return False
    if not mime:
        return False
    return mime in allowed[ext]


def process_text_translation(message, text: str, target_lang: str):
    try:
        bot.send_chat_action(message.chat.id, "typing")
        translated = translate_text(text, target_lang)
        send_translation_as_code(message, translated)
    except Exception as e:
        main_logger.error(f"Text translation error: {e}", exc_info=True)
        bot.reply_to(message, "Ошибка перевода. Попробуйте еще раз.", reply_markup=get_main_keyboard())


def process_photo_translation(message, file_path: str, target_lang: str, image_mime: str):
    try:
        bot.send_chat_action(message.chat.id, "typing")
        with open(file_path, "rb") as f:
            image_bytes = f.read()
        translated = translate_image(image_bytes, image_mime, target_lang)
        send_translation_as_code(message, translated)
    except google_exceptions.NotFound as e:
        main_logger.error(f"Photo translation error (Gemini model): {e}", exc_info=True)
        bot.reply_to(
            message,
            "Ошибка Gemini: указанная модель недоступна для вашего API-ключа.\n"
            f"Сейчас используется: {GEMINI_MODEL_NAME}",
            reply_markup=get_main_keyboard(),
        )
    except google_exceptions.ResourceExhausted as e:
        main_logger.error(f"Photo translation error (Gemini quota): {e}", exc_info=True)
        bot.reply_to(
            message,
            "Ошибка Gemini: превышен лимит бесплатного тарифа. "
            "Подождите ~1 минуту и попробуйте снова.",
            reply_markup=get_main_keyboard(),
        )
    except Exception as e:
        main_logger.error(f"Photo translation error: {e}", exc_info=True)
        bot.reply_to(message, "Ошибка обработки изображения.", reply_markup=get_main_keyboard())
    finally:
        _safe_unlink(file_path)


def process_pdf_translation(message, file_path: str, target_lang: str):
    ready_txt = None
    send_ok = False
    try:
        bot.send_chat_action(message.chat.id, "typing")
        text, source_kind = extract_text_from_document(file_path, ".pdf")

        if not text:
            setup_hint = ""
            if pytesseract is None or convert_from_path is None:
                setup_hint = (
                    "\n\nДля OCR установите зависимости: pytesseract + pdf2image, "
                    "Tesseract OCR и Poppler (Windows)."
                )
            bot.reply_to(
                message,
                "Не удалось извлечь текст из PDF." + setup_hint,
                reply_markup=get_main_keyboard(),
            )
            return

        translated = translate_text(text, target_lang)
        prefix = "[OCR]\n" if source_kind == "pdf_ocr" else ""
        ready_txt = os.path.join(
            READY_DIR,
            f"pdf_translation_{message.chat.id}_{message.message_id}_{uuid.uuid4().hex}.txt",
        )
        with open(ready_txt, "w", encoding="utf-8") as f:
            f.write(prefix + translated)

        send_translation_as_code(message, prefix + translated)
        send_ok = True
    except Exception as e:
        main_logger.error(f"PDF translation error: {e}", exc_info=True)
        bot.reply_to(message, "Ошибка обработки PDF.", reply_markup=get_main_keyboard())
    finally:
        _maybe_delete_ready_artifact(ready_txt, send_ok)
        _safe_unlink(file_path)


def process_word_fill_translation(
    message,
    file_path: str,
    extension: str,
    target_lang: str,
    word_mode: str = WORD_MODE_TABLE,
):
    converted_path = None
    converted_workdir = None
    output_path = None
    send_ok = False
    try:
        bot.send_chat_action(message.chat.id, "typing")
        docx_input = file_path
        if extension.lower() == ".doc":
            converted_path, converted_workdir = convert_doc_to_docx_file(file_path)
            if not converted_path:
                bot.reply_to(
                    message,
                    "Не удалось конвертировать DOC в DOCX. Установите LibreOffice (soffice в PATH).",
                    reply_markup=get_main_keyboard(),
                )
                return
            docx_input = converted_path

        output_path = os.path.join(READY_DIR, f"translated_{uuid.uuid4().hex}.docx")
        if word_mode == WORD_MODE_APPEND:
            n_para = fill_docx_append_translation_after_pagebreak(docx_input, output_path, target_lang)
            if n_para == 0:
                bot.reply_to(
                    message,
                    "В основном тексте нет непустых абзацев (всё в таблицах или документ пуст). "
                    "Попробуйте режим «соседний столбец» или добавьте текст в обычные абзацы.",
                    reply_markup=get_main_keyboard(),
                )
                return
            translated_cells = n_para
            caption = (
                f"Конец документа: перевод после разрыва страницы ({n_para} абз., {target_lang})."
            )
        else:
            translated_cells = fill_docx_bilingual_columns(docx_input, output_path, target_lang)
            caption = f"Соседний столбец: заполнил {translated_cells} пустых ячеек ({target_lang})."
            if translated_cells == 0:
                bot.reply_to(
                    message,
                    "Не найдено пар ячеек, где одна сторона пустая. Проверьте таблицы или выберите перевод в конце документа.",
                    reply_markup=get_main_keyboard(),
                )
                return

        with open(output_path, "rb") as f:
            bot.send_document(
                message.chat.id,
                f,
                caption=caption,
            )
        send_ok = True
    except google_exceptions.NotFound as e:
        main_logger.error(f"Word fill translation error (Gemini model): {e}", exc_info=True)
        bot.reply_to(
            message,
            "Ошибка Gemini: указанная модель недоступна для вашего API-ключа.\n"
            f"Сейчас используется: {GEMINI_MODEL_NAME}\n"
            "Добавьте в config.txt строку GEMINI_MODEL=... (например, models/gemini-3-flash-preview) "
            "или обновите google-generativeai.",
            reply_markup=get_main_keyboard(),
        )
    except google_exceptions.ResourceExhausted as e:
        main_logger.error(f"Word fill translation error (Gemini quota): {e}", exc_info=True)
        bot.reply_to(
            message,
            "Ошибка Gemini: превышен лимит бесплатного тарифа (квота/скорость запросов).\n"
            "Подождите ~1 минуту и попробуйте снова, либо включите платный план/другой ключ.\n"
            "Word-режим переводит пакетом (обычно 1 запрос на документ), но при 429 Gemini может попросить подождать.",
            reply_markup=get_main_keyboard(),
        )
    except ValueError as e:
        main_logger.error(f"Word fill translation error (input/batch): {e}", exc_info=True)
        bot.reply_to(message, str(e), reply_markup=get_main_keyboard())
    except Exception as e:
        main_logger.error(f"Word fill translation error: {e}", exc_info=True)
        bot.reply_to(message, "Ошибка обработки Word-документа.", reply_markup=get_main_keyboard())
    finally:
        _maybe_delete_ready_artifact(output_path, send_ok)
        _safe_unlink(file_path)
        if converted_path:
            _safe_unlink(converted_path)
        if converted_workdir:
            _safe_rmtree(converted_workdir)


@bot.message_handler(commands=["start"])
def handle_start(message):
    user_id = message.from_user.id
    if not is_user_allowed(user_id):
        bot.reply_to(message, "Доступ запрещен. Обратитесь к администратору.")
        return
    current = get_target_language(user_id)
    text = (
        "Бот-переводчик готов.\n\n"
        "Нажмите кнопку режима, затем отправьте нужный текст/документ.\n\n"
        f"Текущий язык по умолчанию: {current}\n\n"
        "Кнопки:\n"
        "• Перевод на RU / ENG / Другие — перевод текста\n"
        "• Перевод PDF — выбор языка, затем перевод PDF (с OCR при необходимости)\n"
        "• Перевод Word — режим (столбец / конец документа), затем язык и файл\n"
        "• Перевод фото — выбор языка, затем изображение (как фото или как файл)"
    )
    bot.reply_to(message, text, reply_markup=get_main_keyboard())


def _photo_extension_for_mime(mime: str) -> str:
    m = (mime or "").lower()
    if m == "image/png":
        return ".png"
    if m == "image/webp":
        return ".webp"
    if m == "image/heic":
        return ".heic"
    if m == "image/heif":
        return ".heif"
    return ".jpg"


def _start_photo_translation(message, user_id: int, file_id: str, file_size: int | None, image_mime: str):
    state_data = get_user_state(user_id)
    target_lang = state_data.get("target_lang", get_target_language(user_id))
    if file_size and file_size > MAX_PHOTO_SIZE_BYTES:
        bot.reply_to(
            message,
            f"Изображение слишком большое. Максимум {MAX_PHOTO_SIZE_MB} МБ.",
            reply_markup=get_main_keyboard(),
        )
        return
    try:
        file_info = bot.get_file(file_id)
        binary = bot.download_file(file_info.file_path)
    except Exception as e:
        main_logger.error(f"Photo download error: {e}", exc_info=True)
        bot.reply_to(message, "Не удалось скачать изображение.", reply_markup=get_main_keyboard())
        return

    extension = _photo_extension_for_mime(image_mime)
    temp_path = os.path.join(
        DOWNLOAD_DIR,
        f"tgphoto_{message.chat.id}_{message.message_id}_{uuid.uuid4().hex}{extension}",
    )
    try:
        with open(temp_path, "wb") as temp:
            temp.write(binary)
    except Exception as e:
        main_logger.error(f"Photo save error: {e}", exc_info=True)
        bot.reply_to(message, "Не удалось сохранить изображение.", reply_markup=get_main_keyboard())
        return

    clear_user_state(user_id)
    threading.Thread(
        target=process_photo_translation,
        args=(message, temp_path, target_lang, image_mime or "image/jpeg"),
        daemon=True,
    ).start()
    bot.reply_to(message, "Изображение получено, начинаю перевод...", reply_markup=get_main_keyboard())


@bot.message_handler(content_types=["photo"])
def handle_photo(message):
    user_id = message.from_user.id
    if not is_user_allowed(user_id):
        bot.reply_to(message, "Вы не авторизованы.", reply_markup=get_main_keyboard())
        return

    state_data = get_user_state(user_id)
    if state_data.get("state") != "awaiting_photo":
        bot.reply_to(
            message,
            "Сначала выберите режим кнопкой «Перевод фото» и язык перевода.",
            reply_markup=get_main_keyboard(),
        )
        return

    # Telegram присылает набор превью; берём самое большое.
    photos = message.photo or []
    if not photos:
        bot.reply_to(message, "Не удалось получить изображение.", reply_markup=get_main_keyboard())
        return
    largest = max(photos, key=lambda p: (p.width or 0) * (p.height or 0))
    _start_photo_translation(
        message,
        user_id,
        file_id=largest.file_id,
        file_size=getattr(largest, "file_size", None),
        image_mime="image/jpeg",
    )


@bot.message_handler(content_types=["document"])
def handle_document(message):
    user_id = message.from_user.id
    if not is_user_allowed(user_id):
        bot.reply_to(message, "Вы не авторизованы.", reply_markup=get_main_keyboard())
        return
    state_data = get_user_state(user_id)
    state_name = state_data.get("state")
    if state_name not in ("awaiting_pdf_document", "awaiting_word_document", "awaiting_photo"):
        bot.reply_to(
            message,
            "Сначала выберите режим кнопкой: Перевод PDF / Перевод Word / Перевод фото.",
            reply_markup=get_main_keyboard(),
        )
        return

    filename = (message.document.file_name or "").strip()
    extension = os.path.splitext(filename)[1].lower()
    mime_type = message.document.mime_type

    if state_name == "awaiting_photo":
        mime_l = (mime_type or "").lower()
        allowed_image_exts = (".jpg", ".jpeg", ".png", ".webp", ".heic", ".heif")
        if not mime_l.startswith("image/") and extension not in allowed_image_exts:
            bot.reply_to(
                message,
                "В режиме «Перевод фото» отправьте изображение (JPG, PNG, WEBP, HEIC).",
                reply_markup=get_main_keyboard(),
            )
            return
        _start_photo_translation(
            message,
            user_id,
            file_id=message.document.file_id,
            file_size=message.document.file_size,
            image_mime=mime_l or "image/jpeg",
        )
        return

    if extension not in (".pdf", ".doc", ".docx"):
        bot.reply_to(message, "Разрешены только файлы PDF, DOC или DOCX.", reply_markup=get_main_keyboard())
        return

    if not is_allowed_document_mime(extension, mime_type):
        bot.reply_to(
            message,
            "Тип файла не прошёл проверку безопасности (MIME не совпадает с расширением). "
            "Переименованные/поддельные вложения не принимаются.",
            reply_markup=get_main_keyboard(),
        )
        return

    file_info = bot.get_file(message.document.file_id)
    binary = bot.download_file(file_info.file_path)
    temp_path = os.path.join(
        DOWNLOAD_DIR,
        f"tgdoc_{message.chat.id}_{message.message_id}_{uuid.uuid4().hex}{extension}",
    )
    with open(temp_path, "wb") as temp:
        temp.write(binary)

    if state_name == "awaiting_pdf_document":
        if extension != ".pdf":
            _safe_unlink(temp_path)
            bot.reply_to(message, "В этом режиме нужен строго PDF.", reply_markup=get_main_keyboard())
            return
        if message.document.file_size > MAX_PDF_SIZE_BYTES:
            _safe_unlink(temp_path)
            bot.reply_to(message, f"Файл слишком большой. Максимум {MAX_PDF_SIZE_MB} МБ.", reply_markup=get_main_keyboard())
            return
        target_lang = state_data.get("target_lang", get_target_language(user_id))
        clear_user_state(user_id)
        threading.Thread(target=process_pdf_translation, args=(message, temp_path, target_lang), daemon=True).start()
        bot.reply_to(message, "PDF получен, начинаю перевод...", reply_markup=get_main_keyboard())
        return

    if extension not in (".docx", ".doc"):
        _safe_unlink(temp_path)
        bot.reply_to(message, "В Word-режиме нужен строго DOCX или DOC.", reply_markup=get_main_keyboard())
        return
    if message.document.file_size > MAX_DOC_SIZE_BYTES:
        _safe_unlink(temp_path)
        bot.reply_to(message, f"Файл слишком большой. Максимум {MAX_DOC_SIZE_MB} МБ.", reply_markup=get_main_keyboard())
        return

    target_lang = state_data.get("target_lang", get_target_language(user_id))
    word_mode = state_data.get("word_mode", WORD_MODE_TABLE)
    clear_user_state(user_id)
    threading.Thread(
        target=process_word_fill_translation,
        args=(message, temp_path, extension, target_lang, word_mode),
        daemon=True,
    ).start()
    bot.reply_to(message, "Word-документ получен, выполняю перевод...", reply_markup=get_main_keyboard())


@bot.message_handler(content_types=["text"], func=lambda m: True)
def handle_text(message):
    user_id = message.from_user.id
    if not is_user_allowed(user_id):
        bot.reply_to(message, "Вы не авторизованы.", reply_markup=get_main_keyboard())
        return

    text = (message.text or "").strip()
    user_key = str(user_id)
    state_data = USER_STATES.get(user_key, {})
    state = state_data.get("state")

    # Allow returning to the main menu from any intermediate state.
    if text in (BTN_BACK, BTN_CANCEL):
        clear_user_state(user_id)
        bot.reply_to(message, "Главное меню.", reply_markup=get_main_keyboard())
        return

    if state == "awaiting_word_mode_choice":
        if text == BTN_WORD_COLUMN:
            set_user_state(user_id, "awaiting_word_lang_choice", word_mode=WORD_MODE_TABLE)
            bot.reply_to(
                message,
                "Выберите целевой язык перевода для Word.",
                reply_markup=get_lang_keyboard(),
            )
            return
        if text == BTN_WORD_END:
            set_user_state(user_id, "awaiting_word_lang_choice", word_mode=WORD_MODE_APPEND)
            bot.reply_to(
                message,
                "Выберите целевой язык перевода для Word.",
                reply_markup=get_lang_keyboard(),
            )
            return
        bot.reply_to(
            message,
            "Нажмите кнопку: перевод в соседнем столбце таблицы или в конце документа после разрыва страницы.",
            reply_markup=get_word_mode_keyboard(),
        )
        return

    if text == BTN_TEXT_RU:
        set_target_language(user_id, "RU")
        set_user_state(user_id, "awaiting_text", target_lang="RU")
        bot.reply_to(message, "Отправьте текст для перевода на RU.", reply_markup=get_cancel_keyboard())
        return
    if text == BTN_TEXT_EN:
        set_target_language(user_id, "EN")
        set_user_state(user_id, "awaiting_text", target_lang="EN")
        bot.reply_to(message, "Отправьте текст для перевода на ENG.", reply_markup=get_cancel_keyboard())
        return
    if text == BTN_TEXT_OTHER:
        set_user_state(user_id, "awaiting_text_custom_lang")
        bot.reply_to(
            message,
            "Введите язык перевода вручную (например: DE, ES, Arabic), затем отправьте текст.",
            reply_markup=get_cancel_keyboard(),
        )
        return
    if text == BTN_PDF:
        set_user_state(user_id, "awaiting_pdf_lang_choice")
        bot.reply_to(
            message,
            "Выберите целевой язык перевода для PDF.",
            reply_markup=get_lang_keyboard(),
        )
        return
    if text == BTN_PHOTO:
        set_user_state(user_id, "awaiting_photo_lang_choice")
        bot.reply_to(
            message,
            "Выберите целевой язык перевода для фото.",
            reply_markup=get_lang_keyboard(),
        )
        return
    if text == BTN_WORD:
        set_user_state(user_id, "awaiting_word_mode_choice")
        bot.reply_to(
            message,
            "Как разместить перевод в Word?",
            reply_markup=get_word_mode_keyboard(),
        )
        return

    if state == "awaiting_pdf_lang_choice":
        if text == BTN_RU:
            target = "RU"
        elif text == BTN_ENG:
            target = "EN"
        elif text == BTN_OTHER:
            set_user_state(user_id, "awaiting_pdf_custom_lang")
            bot.reply_to(message, "Введите язык для PDF-перевода.", reply_markup=get_cancel_keyboard())
            return
        else:
            bot.reply_to(message, "Выберите RU / ENG / Другие.", reply_markup=get_lang_keyboard())
            return
        set_target_language(user_id, target)
        set_user_state(user_id, "awaiting_pdf_document", target_lang=target)
        bot.reply_to(
            message,
            f"Язык установлен: {target}. Отправьте PDF-файл.",
            reply_markup=get_cancel_keyboard(),
        )
        return

    if state == "awaiting_pdf_custom_lang":
        lang = normalize_target_lang(text[:40])
        set_target_language(user_id, lang)
        set_user_state(user_id, "awaiting_pdf_document", target_lang=lang)
        bot.reply_to(
            message,
            f"Язык установлен: {lang}. Отправьте PDF-файл.",
            reply_markup=get_cancel_keyboard(),
        )
        return

    if state == "awaiting_photo_lang_choice":
        if text == BTN_RU:
            target = "RU"
        elif text == BTN_ENG:
            target = "EN"
        elif text == BTN_OTHER:
            set_user_state(user_id, "awaiting_photo_custom_lang")
            bot.reply_to(message, "Введите язык для перевода фото.", reply_markup=get_cancel_keyboard())
            return
        else:
            bot.reply_to(message, "Выберите RU / ENG / Другие.", reply_markup=get_lang_keyboard())
            return
        set_target_language(user_id, target)
        set_user_state(user_id, "awaiting_photo", target_lang=target)
        bot.reply_to(
            message,
            f"Язык установлен: {target}. Отправьте изображение (как фото или как файл).",
            reply_markup=get_cancel_keyboard(),
        )
        return

    if state == "awaiting_photo_custom_lang":
        lang = normalize_target_lang(text[:40])
        set_target_language(user_id, lang)
        set_user_state(user_id, "awaiting_photo", target_lang=lang)
        bot.reply_to(
            message,
            f"Язык установлен: {lang}. Отправьте изображение (как фото или как файл).",
            reply_markup=get_cancel_keyboard(),
        )
        return

    if state == "awaiting_word_lang_choice":
        wm = state_data.get("word_mode", WORD_MODE_TABLE)
        if text == BTN_RU:
            target = "RU"
        elif text == BTN_ENG:
            target = "EN"
        elif text == BTN_OTHER:
            set_user_state(user_id, "awaiting_word_custom_lang", word_mode=wm)
            bot.reply_to(message, "Введите язык для Word-перевода.", reply_markup=get_cancel_keyboard())
            return
        else:
            bot.reply_to(message, "Выберите RU / ENG / Другие.", reply_markup=get_lang_keyboard())
            return
        set_target_language(user_id, target)
        set_user_state(user_id, "awaiting_word_document", target_lang=target, word_mode=wm)
        bot.reply_to(message, "Теперь отправьте DOCX или DOC.", reply_markup=get_cancel_keyboard())
        return

    if state == "awaiting_word_custom_lang":
        lang = normalize_target_lang(text[:40])
        wm = state_data.get("word_mode", WORD_MODE_TABLE)
        set_target_language(user_id, lang)
        set_user_state(user_id, "awaiting_word_document", target_lang=lang, word_mode=wm)
        bot.reply_to(message, f"Язык установлен: {lang}. Теперь отправьте DOCX или DOC.", reply_markup=get_cancel_keyboard())
        return

    if state == "awaiting_text_custom_lang":
        lang = normalize_target_lang(text[:40])
        set_target_language(user_id, lang)
        set_user_state(user_id, "awaiting_text", target_lang=lang)
        bot.reply_to(message, f"Язык установлен: {lang}. Теперь отправьте текст для перевода.", reply_markup=get_cancel_keyboard())
        return

    if state == "awaiting_text":
        target_lang = normalize_target_lang(state_data.get("target_lang", get_target_language(user_id)))
        clear_user_state(user_id)
        threading.Thread(target=process_text_translation, args=(message, text, target_lang), daemon=True).start()
        return

    bot.reply_to(
        message,
        "Выберите режим кнопкой: Перевод на RU/ENG/Другие, Перевод PDF или Перевод Word.",
        reply_markup=get_main_keyboard(),
    )


def run_bot():
    main_logger.info("Translate bot is running...")
    while True:
        try:
            # Ignore pending updates after restart to avoid replaying old /start messages.
            bot.polling(none_stop=True, interval=0, timeout=30, skip_pending=True)
        except Exception as e:
            main_logger.error(f"Polling error: {e}", exc_info=True)


if __name__ == "__main__":
    run_bot()
