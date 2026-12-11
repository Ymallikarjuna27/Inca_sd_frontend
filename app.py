
#new code

"""
Vashist-SD - SAP SD ticket support bot

Two ways to talk to it:
  1. Microsoft Teams (Bot Framework)  ->  POST /api/messages
  2. Custom web chat frontend         ->  POST /api/chat   {"message": "..."}

Both forward the question to the SAP SD RAG API (RAG_API_URL + /rag/query).

Teams chats also send:
  - the user's email (user_id) so the backend can keep per-user memory and
    recognise admins,
  - the conversation ID so files the user attached in this chat are searched,
and files attached in a personal chat are sent to RAG_API_URL + /chat/upload
with an X-Upload-Scope header (permanent | temporary).

Upload scope rules:
  - Non-admin users: the file is uploaded immediately with scope "temporary"
    (private to the user and the conversation).
  - Admin users (ADMIN_EMAILS): the file is downloaded and validated, then held
    in a short-lived in-memory pending upload while the bot asks how to store
    it: "Permanent and shared", "Temporary for 60 minutes" or "Cancel". This is
    an Adaptive Card (Action.Submit); the text commands "Upload permanently",
    "Upload temporarily" and "Cancel upload" work as a fallback.

IMPORTANT: the pending-upload state is in memory, per process. It is
single-instance state and is lost if the frontend Azure Web App restarts or
scales out. If that happens the admin simply attaches the file again.

The SAP SD system prompt lives on the RAG API side (SYSTEM_PROMPT environment
variable of the backend, defaulting to the one in main.py), not here.
"""

import asyncio
import hmac
import json
import logging
import mimetypes
import os
import re
import secrets
import sys
import threading
import time
from collections.abc import Mapping
from dataclasses import dataclass
from typing import Optional
from urllib.error import HTTPError, URLError
from urllib.parse import quote, urlencode
from urllib.request import Request, urlopen

from aiohttp import web
from botbuilder.core import ActivityHandler, CardFactory, MessageFactory, TurnContext
from botbuilder.core.integration import aiohttp_error_middleware
from botbuilder.core.teams import TeamsInfo
from botbuilder.integration.aiohttp import (
    CloudAdapter,
    ConfigurationBotFrameworkAuthentication,
)
from botbuilder.schema import Activity, ActivityTypes, Attachment

MICROSOFT_APP_ID = os.getenv("MICROSOFT_APP_ID")
MICROSOFT_APP_PASSWORD = os.getenv("MICROSOFT_APP_PASSWORD")
MICROSOFT_APP_TYPE = os.getenv("MICROSOFT_APP_TYPE")
TENANT_ID = os.getenv("TENANT_ID")
RAG_API_URL = os.getenv("RAG_API_URL")

###############################################################################
# LOGGING (shows up in Azure App Service -> Log stream)
###############################################################################

logging.basicConfig(
    level=logging.INFO,
    stream=sys.stdout,
    format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    force=True,
)
logger = logging.getLogger("inca_mm")

###############################################################################
# SETTINGS
###############################################################################

BOT_NAME = os.getenv("BOT_NAME", "Vashist-SD")
BOT_MODULE = os.getenv("BOT_MODULE", "SAP SD").strip() or "SAP SD"
RAG_TOP_K = int(os.environ.get("RAG_TOP_K", 10))
RAG_TIMEOUT_SECONDS = int(os.environ.get("RAG_TIMEOUT_SECONDS", 120))
UPLOAD_TIMEOUT_SECONDS = int(os.environ.get("UPLOAD_TIMEOUT_SECONDS", 180))

# Must be the same value as CHATBOT_API_KEY on the RAG API (the "chat" key,
# not the admin key). RAG_API_KEY is the existing setting name, and
# CHATBOT_API_KEY is accepted too.
RAG_API_KEY = os.environ.get("RAG_API_KEY") or os.environ.get("CHATBOT_API_KEY", "")

# Files: the backend allows up to 20 MB, so do not download more than that.
MAX_UPLOAD_MB = int(os.environ.get("MAX_UPLOAD_MB", 20))
MAX_FILES_PER_MESSAGE = int(os.environ.get("MAX_FILES_PER_MESSAGE", 5))
MAX_REPLY_CHARS = int(os.environ.get("MAX_REPLY_CHARS", 24000))

# Set LOG_MESSAGE_TEXT=true only while debugging. By default the question and
# answer text are not written to the logs, only their lengths.
LOG_MESSAGE_TEXT = os.environ.get("LOG_MESSAGE_TEXT", "false").lower() == "true"

# For the web chat endpoint. Use your frontend URL in production,
# e.g. ALLOWED_ORIGINS="https://sd.yourcompany.com"
ALLOWED_ORIGINS = os.environ.get("ALLOWED_ORIGINS", "*")

# Admins who may choose permanent (shared) uploads. Comma separated emails,
# e.g. ADMIN_EMAILS="email1@company.com,email2@company.com". This must match
# the ADMIN_EMAILS of the RAG API. The backend still makes the final decision.
# No admin address is hardcoded here.


def normalize_identity(value) -> str:
    """Case-insensitive, whitespace-trimmed form of an email / user ID."""
    return value.strip().lower() if isinstance(value, str) else ""


def parse_email_list(raw) -> set:
    items = (raw or "").replace(";", ",").split(",")
    return {normalize_identity(item) for item in items if normalize_identity(item)}


ADMIN_EMAILS = parse_email_list(os.environ.get("ADMIN_EMAILS", ""))

# How long an admin has to choose where a file is stored, and how many pending
# choices the process keeps at once.
ADMIN_UPLOAD_CHOICE_TTL_SECONDS = int(
    os.environ.get("ADMIN_UPLOAD_CHOICE_TTL_SECONDS", 300)
)
ADMIN_UPLOAD_PENDING_MAX = int(os.environ.get("ADMIN_UPLOAD_PENDING_MAX", 100))

FILE_INFO_TYPE = "application/vnd.microsoft.teams.file.download.info"
FILES_PERSONAL_ONLY = (
    "I can only read files that you attach in a personal (one-to-one) chat "
    "with me. Please open a chat with me and attach the file there."
)
FILES_UNREADABLE = (
    "I could not read this attachment type. Please attach a supported document "
    "in a personal (one-to-one) chat with me."
)

# Only these two values are ever sent in X-Upload-Scope.
UPLOAD_SCOPE_PERMANENT = "permanent"
UPLOAD_SCOPE_TEMPORARY = "temporary"
VALID_UPLOAD_SCOPES = (UPLOAD_SCOPE_PERMANENT, UPLOAD_SCOPE_TEMPORARY)
CHOICE_CANCEL = "cancel"

# Text commands (fallback when the Adaptive Card cannot be used).
UPLOAD_TEXT_COMMANDS = {
    "upload permanently": UPLOAD_SCOPE_PERMANENT,
    "upload temporarily": UPLOAD_SCOPE_TEMPORARY,
    "cancel upload": CHOICE_CANCEL,
}

MSG_CHOICE_GONE = (
    "This upload choice has already been processed or has expired. "
    "Please attach the file again if you still need it."
)
MSG_CHOICE_EXPIRED = "The upload choice expired. Please attach the file again."
MSG_CHOICE_STALE = (
    "This upload choice is no longer valid because a newer file was attached. "
    "Please use the latest choice."
)
MSG_CHOICE_BUSY = "This upload choice is already being processed."
MSG_CHOICE_FORBIDDEN = (
    "Only administrators can add files to the shared knowledge base."
)
MSG_CHOICE_INVALID = "That upload option is not valid. Please choose again."
MSG_CHOICE_CANCELLED = "Upload cancelled. The file was not stored."
MSG_CANNOT_IDENTIFY = "I could not identify you, so I cannot process this upload choice."

# NOTE: RAG_API_URL is read from the environment above. Do NOT hardcode it here.

logger.info("=" * 80)
logger.info("%s STARTING", BOT_NAME)
logger.info("=" * 80)
logger.info("APP ID          : %r", MICROSOFT_APP_ID)
logger.info("APP TYPE        : %r", MICROSOFT_APP_TYPE)
logger.info("TENANT ID       : %r", TENANT_ID)
logger.info("PASSWORD EXISTS : %s", bool(MICROSOFT_APP_PASSWORD))
logger.info("RAG API URL     : %r", RAG_API_URL)
logger.info("RAG API KEY SET : %s", bool(RAG_API_KEY))
logger.info("ADMIN COUNT     : %s", len(ADMIN_EMAILS))
logger.info(
    "ADMIN UPLOAD CHOICE TTL=%ss PENDING MAX=%s",
    ADMIN_UPLOAD_CHOICE_TTL_SECONDS,
    ADMIN_UPLOAD_PENDING_MAX,
)
if not RAG_API_KEY:
    logger.warning(
        "RAG_API_KEY (or CHATBOT_API_KEY) is empty: the RAG API will answer 401."
    )
if not ADMIN_EMAILS:
    logger.warning(
        "ADMIN_EMAILS is empty: nobody will be offered the permanent upload choice."
    )

###############################################################################
# BOT FRAMEWORK CONFIG + ADAPTER
###############################################################################


class DefaultConfig:
    # Property names must match what the Bot Framework SDK expects
    APP_ID = MICROSOFT_APP_ID
    APP_PASSWORD = MICROSOFT_APP_PASSWORD
    APP_TYPE = MICROSOFT_APP_TYPE
    APP_TENANTID = TENANT_ID


config = DefaultConfig()

auth = ConfigurationBotFrameworkAuthentication(config)

adapter = CloudAdapter(auth)

###############################################################################
# USER IDENTITY
# The email is the memory key and decides admin rights in the RAG API
# (ADMIN_EMAILS), so it must be the real email, not a made-up value.
###############################################################################

EMAIL_CACHE_SECONDS = 24 * 60 * 60
FALLBACK_CACHE_SECONDS = 5 * 60

_user_key_cache = {}
_graph_token = {"value": None, "expires": 0.0}


def get_graph_token():
    """App-only Graph token using the bot's own app registration."""
    if _graph_token["value"] and _graph_token["expires"] > time.time() + 60:
        return _graph_token["value"]

    if not (MICROSOFT_APP_ID and MICROSOFT_APP_PASSWORD and TENANT_ID):
        return None

    body = urlencode(
        {
            "client_id": MICROSOFT_APP_ID,
            "client_secret": MICROSOFT_APP_PASSWORD,
            "scope": "https://graph.microsoft.com/.default",
            "grant_type": "client_credentials",
        }
    ).encode("utf-8")

    request = Request(
        f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token",
        data=body,
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        method="POST",
    )

    with urlopen(request, timeout=20) as response:
        data = json.loads(response.read().decode("utf-8"))

    _graph_token["value"] = data.get("access_token")
    _graph_token["expires"] = time.time() + int(data.get("expires_in", 3000))
    return _graph_token["value"]


def graph_lookup_email(aad_object_id):
    """Microsoft Graph: GET /users/{id}. Needs the User.Read.All application permission."""
    try:
        token = get_graph_token()
        if not token:
            return None

        request = Request(
            f"https://graph.microsoft.com/v1.0/users/{quote(aad_object_id)}"
            "?$select=mail,userPrincipalName",
            headers={"Authorization": f"Bearer {token}"},
            method="GET",
        )

        with urlopen(request, timeout=20) as response:
            data = json.loads(response.read().decode("utf-8"))

        return (data.get("mail") or data.get("userPrincipalName") or "").strip() or None

    except HTTPError as error:
        # 403 usually means User.Read.All is not granted / admin consent is missing
        logger.warning("GRAPH LOOKUP HTTP ERROR status=%s", error.code)
        return None
    except Exception:
        logger.exception("GRAPH LOOKUP ERROR")
        return None


async def resolve_user_key(turn_context: TurnContext):
    """
    The user's email (lowercase), used as the memory key and for admin checks.
    Order: Teams roster -> Microsoft Graph -> Teams user ID as a last resort.
    """
    sender = turn_context.activity.from_property
    if not sender:
        return None

    teams_id = sender.id
    aad_object_id = getattr(sender, "aad_object_id", None)
    cache_key = aad_object_id or teams_id
    if not cache_key:
        return None

    cached = _user_key_cache.get(cache_key)
    if cached and cached[1] > time.time():
        return cached[0]

    email = None

    # 1. Teams roster (no extra permission needed)
    try:
        member = await TeamsInfo.get_member(turn_context, teams_id)
        email = (
            getattr(member, "email", None)
            or getattr(member, "user_principal_name", None)
            or ""
        ).strip()
    except Exception as error:
        logger.info("TEAMS ROSTER LOOKUP FAILED: %s", type(error).__name__)

    # 2. Microsoft Graph
    if not email and aad_object_id:
        loop = asyncio.get_running_loop()
        email = await loop.run_in_executor(None, graph_lookup_email, aad_object_id)

    if email:
        user_key = email.strip().lower()
        ttl = EMAIL_CACHE_SECONDS
        logger.info("USER KEY: email found")
    else:
        user_key = teams_id
        ttl = FALLBACK_CACHE_SECONDS
        logger.warning(
            "USER KEY: email not found, using the Teams user ID. Memory still "
            "works, but admin features (permanent uploads, usage question) will not."
        )

    _user_key_cache[cache_key] = (user_key, time.time() + ttl)
    return user_key


def is_admin(user_id) -> bool:
    """
    True when the normalized user ID (email) is listed in ADMIN_EMAILS.
    Case-insensitive and whitespace-trimmed. Never logs the address.
    """
    user = normalize_identity(user_id)
    if not user:
        return False
    return user in {normalize_identity(item) for item in ADMIN_EMAILS}


###############################################################################
# RAG API CALLS (SAP SD tickets knowledge base)
###############################################################################


class RagError(Exception):
    """An error whose message is safe to show to the user in Teams."""


# Safe, fixed messages for /chat/upload failures. The backend response body is
# never shown to Teams users.
UPLOAD_ERROR_MESSAGES = {
    400: (
        "The upload request was not accepted (missing or invalid storage "
        "option). Please attach the file again."
    ),
    401: (
        "The knowledge service rejected the bot's API key. "
        "Please contact the administrator."
    ),
    403: "You do not have permission to add files to the shared knowledge base.",
    413: "The file is larger than the allowed size.",
    415: "This file type is not supported.",
    429: (
        "The limit for temporary files has been reached. Please wait for "
        "earlier files to expire and try again."
    ),
    500: "The knowledge service is unavailable. Please try again later.",
    502: "The knowledge service is unavailable. Please try again later.",
    503: "The knowledge service is unavailable. Please try again later.",
    504: "The knowledge service is unavailable. Please try again later.",
}


def _error_detail(error: HTTPError) -> str:
    try:
        body = json.loads(error.read().decode("utf-8"))
        detail = body.get("detail")
        return detail if isinstance(detail, str) else ""
    except Exception:
        return ""


def _rag_url(path: str) -> str:
    if not RAG_API_URL:
        logger.error("RAG_API_URL is empty")
        raise RagError("The knowledge service is not configured (RAG_API_URL is empty).")
    return f"{RAG_API_URL.rstrip('/')}{path}"


def _send(request: Request, timeout: int, action: str) -> dict:
    """Run one backend request and turn every failure into a RagError."""
    is_upload = action == "RAG UPLOAD"
    try:
        with urlopen(request, timeout=timeout) as response:
            return json.loads(response.read().decode("utf-8"))

    except HTTPError as error:
        if is_upload:
            # Upload errors can echo file content or credentials: log the
            # status code only and show a fixed message to the user.
            logger.error("%s HTTP ERROR status=%s", action, error.code)
            raise RagError(
                UPLOAD_ERROR_MESSAGES.get(
                    error.code,
                    f"The knowledge service returned an error ({error.code}). "
                    "Please try again.",
                )
            )
        detail = _error_detail(error)
        logger.error(
            "%s HTTP ERROR status=%s reason=%s body=%s",
            action,
            error.code,
            error.reason,
            detail[:500],
        )
        if error.code == 401:
            raise RagError(
                "The knowledge service rejected the bot's API key. "
                "Please contact the administrator."
            )
        raise RagError(
            f"The knowledge service returned an error ({error.code}). Please try again."
        )

    except TimeoutError:
        logger.error("%s TIMEOUT after %ss", action, timeout)
        raise RagError("The knowledge service took too long to respond. Please try again.")

    except URLError as error:
        if is_upload:
            logger.error("%s CONNECTION ERROR", action)
        else:
            logger.error("%s CONNECTION ERROR error=%s", action, error)
        raise RagError("Unable to connect to the knowledge service.")

    except json.JSONDecodeError:
        if is_upload:
            logger.error("INVALID RAG API RESPONSE (%s)", action)
        else:
            logger.exception("INVALID RAG API RESPONSE (%s)", action)
        raise RagError("The knowledge service returned an invalid response.")


def call_rag_query_full(user_message, user_id=None, user_name=None, conversation_id=None):
    """Send the question to the RAG API. Returns (answer text, buttons).

    buttons is a list of {"id", "label"} the backend wants shown (for example Yes / No);
    it is empty for an ordinary answer and when the backend does not send the field.
    """
    rag_url = _rag_url("/rag/query")

    payload_dict = {
        "question": user_message,
        "top_k": RAG_TOP_K,
    }
    if user_id:
        payload_dict["user_id"] = user_id
        payload_dict["user_name"] = user_name or ""
    if conversation_id:
        # Lets the backend also search this user's files from this chat.
        payload_dict["conversation_id"] = conversation_id

    headers = {
        "Content-Type": "application/json",
        "Accept": "application/json",
    }
    if RAG_API_KEY:
        headers["x-api-key"] = RAG_API_KEY

    logger.info(
        "RAG REQUEST url=%s question_chars=%s top_k=%s memory_user=%s files_scope=%s",
        rag_url,
        len(user_message),
        RAG_TOP_K,
        bool(user_id),
        bool(conversation_id),
    )
    if LOG_MESSAGE_TEXT:
        logger.info("RAG QUESTION: %r", user_message)

    request = Request(
        rag_url,
        data=json.dumps(payload_dict).encode("utf-8"),
        headers=headers,
        method="POST",
    )

    data = _send(request, RAG_TIMEOUT_SECONDS, "RAG QUERY")
    answer = (data.get("answer") or "").strip()
    logger.info("RAG OK answer_chars=%s", len(answer))
    if LOG_MESSAGE_TEXT:
        logger.info("RAG ANSWER: %s", answer[:1000])

    if not answer:
        logger.warning("RAG API returned an empty answer")
        raise RagError("Sorry, the knowledge service did not return an answer.")
    choices = []
    for item in data.get("choices") or []:
        if isinstance(item, dict) and item.get("id") and item.get("label"):
            choices.append({"id": str(item["id"]), "label": str(item["label"])})
    return answer, choices


def call_rag_query(user_message, user_id=None, user_name=None, conversation_id=None) -> str:
    """Same call, answer text only (used by the web chat)."""
    return call_rag_query_full(user_message, user_id, user_name, conversation_id)[0]


def call_rag_upload(
    data: bytes, file_name, user_id, user_name, conversation_id, upload_scope
) -> dict:
    """
    Send one file to the backend POST /chat/upload.

    upload_scope must be exactly "permanent" or "temporary"; it is sent in the
    X-Upload-Scope header. Any other value is rejected before a request is made.
    """
    if upload_scope not in VALID_UPLOAD_SCOPES:
        logger.error("RAG UPLOAD rejected: invalid upload scope")
        raise RagError("That upload option is not valid.")

    if not user_id:
        raise RagError("I could not identify you, so I cannot accept files.")

    rag_url = _rag_url("/chat/upload")

    # The backend URL-decodes these headers, so special characters in file
    # names and Teams conversation IDs survive.
    headers = {
        "Content-Type": "application/octet-stream",
        "Accept": "application/json",
        "X-File-Name": quote(file_name),
        "X-User-Id": quote(user_id),
        "X-User-Name": quote(user_name or ""),
        "X-Conversation-Id": quote(conversation_id or ""),
        "X-Upload-Scope": upload_scope,
    }
    if RAG_API_KEY:
        headers["x-api-key"] = RAG_API_KEY

    logger.info(
        "RAG UPLOAD filename_exists=%s size_bytes=%s scope=%s",
        bool(file_name),
        len(data),
        upload_scope,
    )
    request = Request(rag_url, data=data, headers=headers, method="POST")
    result = _send(request, UPLOAD_TIMEOUT_SECONDS, "RAG UPLOAD")
    logger.info("RAG UPLOAD OK scope=%s", upload_scope)
    return result


def download_attachment(url: str) -> bytes:
    """Download a file Teams offered, never reading more than the size limit."""
    if not url.lower().startswith("https://"):
        raise RagError("The file link is not valid.")

    limit = MAX_UPLOAD_MB * 1024 * 1024
    try:
        with urlopen(url, timeout=60) as response:
            data = response.read(limit + 1)
    except Exception as error:
        logger.error("ATTACHMENT DOWNLOAD ERROR: %s", type(error).__name__)
        raise RagError("I could not download that file from Teams. Please try again.")

    if len(data) > limit:
        raise RagError(f"The file is larger than {MAX_UPLOAD_MB} MB.")
    return data


def upload_attachment(name, url, user_id, user_name, conversation_id, upload_scope) -> dict:
    return call_rag_upload(
        download_attachment(url),
        name,
        user_id,
        user_name,
        conversation_id,
        upload_scope,
    )


def safe_expiry_minutes(value) -> Optional[int]:
    """The backend's expires_in_minutes as a positive int, or None if unusable."""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    if value <= 0 or value != value or value == float("inf"):
        return None
    return int(value)


def describe_upload(result: dict, file_name: str) -> str:
    """Confirmation for the immediate (non-admin) upload path."""
    result = result if isinstance(result, Mapping) else {}
    if result.get("scope") == "permanent":
        return f"{file_name} was added to the {BOT_MODULE} knowledge base."
    minutes = safe_expiry_minutes(result.get("expires_in_minutes"))
    window = f"the next {minutes} minutes" if minutes else "a limited time"
    return (
        f"{file_name} is ready. I will use it to answer your questions in this "
        f"chat for {window}. It is private to you and is not added to the "
        "knowledge base."
    )


def describe_admin_upload(result: dict, file_name: str, upload_scope: str) -> str:
    """Confirmation after an admin picked a storage option."""
    if upload_scope == UPLOAD_SCOPE_PERMANENT:
        return f"{file_name} was added permanently to the shared {BOT_MODULE} knowledge base."
    result = result if isinstance(result, Mapping) else {}
    minutes = safe_expiry_minutes(result.get("expires_in_minutes"))
    expiry = f"in {minutes} minutes" if minutes else "after a limited time"
    return (
        f"{file_name} was uploaded temporarily. It is private to this "
        f"conversation and will expire {expiry}."
    )


async def ask_rag(
    user_message: str,
    user_id=None,
    user_name=None,
    conversation_id=None,
) -> str:
    """Run the blocking RAG call in a thread so the event loop is not blocked."""
    loop = asyncio.get_running_loop()
    return await loop.run_in_executor(
        None, call_rag_query, user_message, user_id, user_name, conversation_id
    )


async def ask_rag_full(user_message, user_id=None, user_name=None, conversation_id=None):
    """Like ask_rag, but returns (answer, buttons)."""
    loop = asyncio.get_running_loop()
    return await loop.run_in_executor(
        None, call_rag_query_full, user_message, user_id, user_name, conversation_id
    )


def choice_card(answer: str, choices: list) -> Attachment:
    """Adaptive Card with one button per choice. A click comes back as activity.value."""
    prompt = (answer or "").split("\n\n")[0].strip() or "Please choose:"
    return Attachment(
        content_type="application/vnd.microsoft.card.adaptive",
        content={
            "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
            "type": "AdaptiveCard",
            "version": "1.4",
            "body": [{"type": "TextBlock", "text": prompt, "wrap": True}],
            "actions": [
                {"type": "Action.Submit", "title": item["label"],
                 "data": {"rag_choice": item["id"], "rag_label": item["label"]}}
                for item in choices
            ],
        },
    )


def button_choice(activity) -> str:
    """The id of a clicked backend button, or ''."""
    value = getattr(activity, "value", None)
    if isinstance(value, dict) and value.get("rag_choice"):
        return str(value["rag_choice"]).strip()
    return ""


###############################################################################
# PENDING ADMIN UPLOADS (in memory, single instance)
#
# A pending upload holds a validated file until the admin chooses where to
# store it. It is scoped by (normalized user_id, conversation_id), lives for
# ADMIN_UPLOAD_CHOICE_TTL_SECONDS, and there is at most one per scope.
# It never stores a Teams download URL, auth header, token or API key, and it
# is never placed in conversation memory.
###############################################################################


def now() -> float:
    return time.time()


@dataclass(eq=False)
class PendingUpload:
    token: str
    user_id: str
    conversation_id: str
    file_name: str
    data: bytearray
    size: int
    content_type: str
    created_at: float
    expires_at: float
    activity_id: Optional[str]
    original_text: str
    status: str = "pending"  # "pending" | "processing"


_pending_lock = threading.Lock()
_pending_uploads = {}  # (user_id, conversation_id) -> PendingUpload

_SAFE_CONTENT_TYPE = re.compile(r"^[a-z0-9][a-z0-9!#$&^_.+-]*/[a-z0-9][a-z0-9!#$&^_.+-]*$")


def _pending_key(user_id, conversation_id):
    return (normalize_identity(user_id), conversation_id or "")


def _wipe(pending: PendingUpload) -> None:
    """Best effort: overwrite and release the cached file bytes."""
    try:
        pending.data[:] = bytes(len(pending.data))
        pending.data.clear()
    except Exception:
        pass


def _purge_expired_locked(current: float) -> int:
    removed = 0
    for key, pending in list(_pending_uploads.items()):
        if pending.expires_at <= current and pending.status != "processing":
            _wipe(pending)
            del _pending_uploads[key]
            removed += 1
    return removed


def cleanup_pending_uploads() -> int:
    """Remove expired pending uploads. Returns how many were removed."""
    with _pending_lock:
        return _purge_expired_locked(now())


def reset_pending_uploads() -> None:
    """Drop all pending uploads (used by tests)."""
    with _pending_lock:
        for pending in _pending_uploads.values():
            _wipe(pending)
        _pending_uploads.clear()


def pending_upload_count() -> int:
    with _pending_lock:
        return len(_pending_uploads)


def sanitize_file_name(name) -> str:
    """A display/storage-safe file name: no path, no control characters."""
    text = (name or "").replace("\\", "/").split("/")[-1]
    text = re.sub(r"[\x00-\x1f\x7f]", "", text).strip()
    if len(text) > 200:
        stem, dot, ext = text.rpartition(".")
        if dot and 0 < len(ext) <= 10:
            text = stem[: 200 - len(ext) - 1] + "." + ext
        else:
            text = text[:200]
    return text or "attachment"


def safe_content_type(file_name: str) -> str:
    guessed = (mimetypes.guess_type(file_name)[0] or "").lower()
    if guessed and _SAFE_CONTENT_TYPE.match(guessed):
        return guessed
    return "application/octet-stream"


def create_pending_upload(
    user_id, conversation_id, file_name, data: bytes, activity_id, original_text
):
    """
    Store a validated file as the one pending upload for this user and
    conversation. A new file replaces (and clears) the earlier one.
    Returns (pending, created). created is False when Teams re-delivered the
    activity that already created this pending upload.
    """
    safe_name = sanitize_file_name(file_name)
    with _pending_lock:
        current = now()
        key = _pending_key(user_id, conversation_id)

        # 1. Purge expired entries first (never entries being processed)
        _purge_expired_locked(current)

        existing = _pending_uploads.get(key)
        if existing is not None:
            if activity_id and existing.activity_id == activity_id:
                return existing, False
            if existing.status == "processing":
                # Never wipe bytes while /chat/upload may still be running
                raise RagError(
                    "Your previous upload is still being processed. "
                    "Please try again shortly."
                )

        # 2. Check capacity BEFORE changing anything, so a rejection leaves
        #    every existing entry (including this user's earlier one) intact.
        #    Replacing the user's own pending entry frees its slot.
        limit = max(1, ADMIN_UPLOAD_PENDING_MAX)
        occupied = len(_pending_uploads) - (1 if existing is not None else 0)
        to_evict = max(0, occupied - limit + 1)
        victims = []
        if to_evict:
            candidates = sorted(
                (
                    (k, p)
                    for k, p in _pending_uploads.items()
                    if p.status == "pending" and k != key
                ),
                key=lambda item: item[1].created_at,
            )
            if len(candidates) < to_evict:
                logger.warning("PENDING UPLOAD rejected: capacity reached")
                raise RagError(
                    "Too many uploads are currently being processed. "
                    "Please try again shortly."
                )
            victims = candidates[:to_evict]

        # 3. Capacity is available: evict the oldest "pending" entries only
        for victim_key, victim in victims:
            _wipe(victim)
            del _pending_uploads[victim_key]
            logger.info("PENDING UPLOAD evicted_oldest=True")

        if existing is not None:
            _wipe(existing)
            del _pending_uploads[key]

        pending = PendingUpload(
            token=secrets.token_urlsafe(24),
            user_id=key[0],
            conversation_id=key[1],
            file_name=safe_name,
            data=bytearray(data),
            size=len(data),
            content_type=safe_content_type(safe_name),
            created_at=current,
            expires_at=current + max(1, ADMIN_UPLOAD_CHOICE_TTL_SECONDS),
            activity_id=activity_id,
            original_text=original_text or "",
        )
        _pending_uploads[key] = pending
        return pending, True


def claim_pending_upload(user_id, conversation_id, token, choice):
    """
    Atomically validate a storage choice and, for permanent/temporary, mark the
    pending upload as "processing" so a second click cannot upload it again.

    token is the card's opaque token (None for the text-command fallback).
    Returns (outcome, pending); outcome is one of:
      "claimed", "cancelled", "gone", "expired", "stale", "busy",
      "forbidden", "invalid".
    Nothing here trusts the card payload alone: the pending upload is looked up
    by the caller's own user and conversation, the token must match it, and
    admin status is re-checked before permanent scope.
    """
    if choice not in VALID_UPLOAD_SCOPES and choice != CHOICE_CANCEL:
        return "invalid", None

    with _pending_lock:
        current = now()
        key = _pending_key(user_id, conversation_id)
        pending = _pending_uploads.get(key)

        if pending is None:
            _purge_expired_locked(current)
            return "gone", None

        if pending.expires_at <= current and pending.status != "processing":
            _wipe(pending)
            del _pending_uploads[key]
            _purge_expired_locked(current)
            return "expired", None

        _purge_expired_locked(current)

        if token is not None and not hmac.compare_digest(
            str(token).encode("utf-8"), pending.token.encode("utf-8")
        ):
            return "stale", None

        if pending.status != "pending":
            return "busy", None

        if choice == UPLOAD_SCOPE_PERMANENT and not is_admin(user_id):
            return "forbidden", None

        if choice == CHOICE_CANCEL:
            _wipe(pending)
            del _pending_uploads[key]
            return "cancelled", pending

        pending.status = "processing"
        return "claimed", pending


def release_pending_upload(pending: PendingUpload) -> None:
    """Upload failed: let the admin choose again (until the choice expires)."""
    with _pending_lock:
        if pending.status == "processing":
            pending.status = "pending"


def finish_pending_upload(pending: PendingUpload) -> None:
    """Upload succeeded: remove the pending state and clear the bytes."""
    with _pending_lock:
        key = _pending_key(pending.user_id, pending.conversation_id)
        if _pending_uploads.get(key) is pending:
            del _pending_uploads[key]
        _wipe(pending)


###############################################################################
# ADMIN CHOICE CARD AND ACTIONS
###############################################################################


def build_upload_choice_card(file_name: str, token: str, has_question: bool) -> dict:
    """
    Adaptive Card with Action.Submit buttons. The submit data holds only the
    opaque pending token and the requested scope: no file bytes, URLs, emails
    or keys.
    """
    minutes = max(1, (max(1, ADMIN_UPLOAD_CHOICE_TTL_SECONDS) + 59) // 60)
    note = (
        f"Choose within {minutes} minutes. You can also reply with: "
        "Upload permanently, Upload temporarily, or Cancel upload."
    )
    if has_question:
        note += " I will answer your question after you choose."

    def action(title, scope):
        return {
            "type": "Action.Submit",
            "title": title,
            "data": {"upload_token": token, "upload_scope": scope},
        }

    return {
        "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
        "type": "AdaptiveCard",
        "version": "1.3",
        "body": [
            {
                "type": "TextBlock",
                "text": f"How should I store {file_name}?",
                "weight": "Bolder",
                "wrap": True,
            },
            {"type": "TextBlock", "text": note, "wrap": True, "isSubtle": True},
        ],
        "actions": [
            action("Permanent and shared", UPLOAD_SCOPE_PERMANENT),
            action("Temporary for 60 minutes", UPLOAD_SCOPE_TEMPORARY),
            action("Cancel", CHOICE_CANCEL),
        ],
    }


def _as_mapping(value) -> Mapping:
    """Teams activity values arrive as dicts, JSON strings or model objects."""
    if isinstance(value, Mapping):
        return value
    if isinstance(value, str):
        try:
            parsed = json.loads(value)
            return parsed if isinstance(parsed, Mapping) else {}
        except Exception:
            return {}
    if value is not None and hasattr(value, "__dict__"):
        return vars(value)
    return {}


def extract_upload_choice(activity):
    """
    (token, choice) when the activity is an upload-card submit, else None.
    Handled before any text handling because the text of a card submit is empty.
    """
    value = _as_mapping(getattr(activity, "value", None))
    if "upload_token" not in value and "upload_scope" not in value:
        return None
    token = value.get("upload_token")
    choice = value.get("upload_scope")
    return (
        token if isinstance(token, str) else "",
        choice if isinstance(choice, str) else "",
    )


def parse_upload_command(text: str):
    """The storage choice for a fallback text command, or None for normal text."""
    normalized = re.sub(r"\s+", " ", (text or "").strip().lower())
    normalized = re.sub(r"[.!\s]+$", "", normalized)
    return UPLOAD_TEXT_COMMANDS.get(normalized)


###############################################################################
# TEAMS HELPERS
###############################################################################


def _attachment_file_info(attachment) -> tuple[str, str]:
    """Read file metadata without assuming Teams content is a plain dict."""
    content = attachment.content
    if isinstance(content, Mapping):
        url = content.get("downloadUrl") or content.get("download_url")
        content_name = content.get("name")
    else:
        url = getattr(content, "downloadUrl", None) or getattr(
            content, "download_url", None
        )
        content_name = getattr(content, "name", None)

    name = attachment.name
    if not isinstance(name, str) or not name.strip():
        name = content_name
    return (
        name if isinstance(name, str) and name.strip() else "",
        url if isinstance(url, str) and url.strip() else "",
    )


def file_attachments(activity):
    """Readable Teams (name, download_url) pairs; the handler enforces personal chat."""
    files = []
    for attachment in activity.attachments or []:
        if attachment.content_type != FILE_INFO_TYPE:
            continue
        name, url = _attachment_file_info(attachment)
        if name and url:
            files.append((name, url))
    return files


def has_unreadable_attachments(activity) -> bool:
    """Attachments exist, but no readable file or ordinary Teams HTML text does."""
    attachments = activity.attachments or []
    if not attachments or file_attachments(activity):
        return False
    # Teams can include an HTML representation alongside a normal text message.
    return (
        any(item.content_type != "text/html" for item in attachments)
        or not clean_message_text(activity)
    )


def clean_message_text(activity) -> str:
    """Message text without the '@BotName' mention Teams adds in channels / group chats."""
    try:
        text = TurnContext.remove_recipient_mention(activity)
    except Exception:
        # Unexpected mention data: remove any <at>...</at> tag ourselves
        text = re.sub(r"<at>.*?</at>", "", activity.text or "", flags=re.IGNORECASE)
    return (text or "").strip()


# Teams sends the same activity again if the bot is slow to answer.
# Remember recent activity IDs so a retry does not trigger a second answer.
SEEN_TTL_SECONDS = 10 * 60
_seen_activities = {}


def already_processed(activity_id) -> bool:
    now_ts = time.time()
    for key in [k for k, expires in _seen_activities.items() if expires < now_ts]:
        del _seen_activities[key]
    if not activity_id:
        return False
    if activity_id in _seen_activities:
        return True
    _seen_activities[activity_id] = now_ts + SEEN_TTL_SECONDS
    return False


async def send_typing(turn_context: TurnContext):
    try:
        await turn_context.send_activity(Activity(type=ActivityTypes.typing))
    except Exception:
        pass


###############################################################################
# TEAMS BOT
###############################################################################


class SupportBot(ActivityHandler):
    async def on_members_added_activity(self, members_added, turn_context: TurnContext):
        for member in members_added:
            if member.id != turn_context.activity.recipient.id:
                await turn_context.send_activity(
                    MessageFactory.text(
                        f"Hi! I'm {BOT_NAME}. Ask me about {BOT_MODULE} tickets and incidents "
                        "and I'll search the knowledge base for you. In a personal chat you can also attach "
                        "a file and ask questions about it."
                    )
                )

    async def on_message_activity(self, turn_context: TurnContext):
        activity = turn_context.activity

        if already_processed(activity.id):
            logger.info("DUPLICATE ACTIVITY IGNORED id=%s", activity.id)
            return

        try:
            user_name = "Unknown User"
            sender = activity.from_property
            if sender and sender.name:
                user_name = sender.name

            # Adaptive Card button: the choice arrives in activity.value, not text
            card_choice = extract_upload_choice(activity)
            if card_choice is not None:
                token, choice = card_choice
                await self._handle_upload_choice(
                    turn_context, choice, token, user_name
                )
                return

            user_message = clean_message_text(activity)
            # A Yes / No button click arrives as a value with no text: send its id as the reply
            clicked = button_choice(activity)
            if clicked and not user_message:
                user_message = clicked
                # Each card is used once: ignore a repeated click on the same card
                card_id = activity.reply_to_id or (activity.conversation.id if activity.conversation else "")
                if already_processed(f"click:{card_id}:{clicked}"):
                    logger.info("REPEATED BUTTON CLICK IGNORED card=%s", card_id)
                    return
                # Replace the card with plain text so its buttons cannot be clicked again
                if activity.reply_to_id:
                    try:
                        label = (activity.value or {}).get("rag_label") or clicked
                        await turn_context.update_activity(
                            Activity(id=activity.reply_to_id, type=ActivityTypes.message,
                                     text=f"You chose: {label}", attachments=[])
                        )
                    except Exception:
                        logger.info("Could not replace the card after the click")
            files = file_attachments(activity)
            attachments = activity.attachments or []
            file_info = [_attachment_file_info(item) for item in attachments]
            conversation_type = getattr(activity.conversation, "conversation_type", None)

            logger.info(
                "ATTACHMENTS count=%s content_types=%s filename_exists=%s "
                "download_url_exists=%s conversation_type=%s",
                len(attachments),
                [item.content_type for item in attachments],
                [bool(name) for name, _ in file_info],
                [bool(url) for _, url in file_info],
                conversation_type,
            )
            if LOG_MESSAGE_TEXT:
                logger.info("TEXT: %r", user_message)

            # Text-command fallback for the storage choice
            # if not attachments and user_message:
            #     command = parse_upload_command(user_message)

            if not files and user_message:
                command = parse_upload_command(user_message)

            
                if command is not None:
                    await self._handle_upload_choice(
                        turn_context, command, None, user_name
                    )
                    return

            if files and conversation_type != "personal":
                files = []
                await turn_context.send_activity(FILES_PERSONAL_ONLY)
                if not user_message:
                    return
            elif not files and has_unreadable_attachments(activity):
                await turn_context.send_activity(FILES_UNREADABLE)
                if not user_message:
                    return

            if not user_message and not files:
                await turn_context.send_activity("Please send a valid message.")
                return

            # Show the "typing..." indicator while the RAG API works
            await send_typing(turn_context)

            user_id = await resolve_user_key(turn_context)
            conversation_id = activity.conversation.id if activity.conversation else None
            loop = asyncio.get_running_loop()
            question_deferred = False

            if files and is_admin(user_id):
                # Admin: ask where to store the file before uploading anything
                question_deferred = await self._offer_admin_upload_choice(
                    turn_context,
                    files,
                    user_id,
                    conversation_id,
                    user_message,
                )
            else:
                # 1. Files first, so a question in the same message can use them.
                #    Non-admin files are always temporary and private.
                for name, url in files[:MAX_FILES_PER_MESSAGE]:
                    try:
                        result = await loop.run_in_executor(
                            None,
                            upload_attachment,
                            name,
                            url,
                            user_id,
                            user_name,
                            conversation_id,
                            UPLOAD_SCOPE_TEMPORARY,
                        )
                        await turn_context.send_activity(describe_upload(result, name))
                    except RagError as error:
                        await turn_context.send_activity(f"I could not use {name}: {error}")

                if len(files) > MAX_FILES_PER_MESSAGE:
                    await turn_context.send_activity(
                        f"Only the first {MAX_FILES_PER_MESSAGE} files were processed."
                    )

            # 2. Then the question, if there is one (an admin's question waits
            #    until the file has been stored)
            if user_message and not question_deferred:
                await self._answer_question(
                    turn_context, user_message, user_id, user_name, conversation_id
                )

        except RagError as error:
            await turn_context.send_activity(str(error))
        except Exception:
            if activity.attachments:
                logger.error("ERROR IN attachment message")
            else:
                logger.exception("ERROR IN on_message_activity")
            await turn_context.send_activity("Unexpected error occurred.")

    async def _answer_question(
        self, turn_context, user_message, user_id, user_name, conversation_id
    ):
        await send_typing(turn_context)
        bot_reply, buttons = await ask_rag_full(user_message, user_id, user_name, conversation_id)
        if len(bot_reply) > MAX_REPLY_CHARS:
            bot_reply = bot_reply[:MAX_REPLY_CHARS] + "\n\n[Answer shortened]"
        if buttons:
            # Real buttons (the card carries the question)
            await turn_context.send_activity(
                Activity(type=ActivityTypes.message,
                         attachments=[choice_card(bot_reply, buttons)])
            )
        else:
            await turn_context.send_activity(bot_reply)
        logger.info("RESPONSE SENT")

    async def _offer_admin_upload_choice(
        self, turn_context, files, user_id, conversation_id, user_message
    ) -> bool:
        """
        Download and validate the admin's file, keep it as a pending upload and
        show the storage choice. Returns True when a choice is pending (so the
        question in the same message waits), False if the file was unusable.
        """
        loop = asyncio.get_running_loop()
        name, url = files[0]

        if len(files) > 1:
            await turn_context.send_activity(
                f"I can ask for one storage choice at a time, so I am using {name}. "
                "Please attach the other files separately."
            )
        if len(files) > MAX_FILES_PER_MESSAGE:
            await turn_context.send_activity(
                f"Only the first {MAX_FILES_PER_MESSAGE} files were processed."
            )

        try:
            data = await loop.run_in_executor(None, download_attachment, url)
            if not data:
                raise RagError("The file is empty.")
        except RagError as error:
            await turn_context.send_activity(f"I could not use {name}: {error}")
            return False

        pending, created = create_pending_upload(
            user_id,
            conversation_id,
            name,
            data,
            turn_context.activity.id,
            user_message,
        )
        logger.info(
            "PENDING UPLOAD created=%s size_bytes=%s content_type=%s has_question=%s",
            created,
            pending.size,
            pending.content_type,
            bool(user_message),
        )
        if not created:
            # Teams re-delivered the same activity: the card was already sent
            return True

        card = build_upload_choice_card(
            pending.file_name, pending.token, bool(user_message)
        )
        await turn_context.send_activity(
            MessageFactory.attachment(CardFactory.adaptive_card(card))
        )
        return True

    async def _handle_upload_choice(self, turn_context, choice, token, user_name):
        """Handle a card button or a text command for the pending upload."""
        user_id = await resolve_user_key(turn_context)
        activity = turn_context.activity
        conversation_id = activity.conversation.id if activity.conversation else None
        if not user_id or not conversation_id:
            await turn_context.send_activity(MSG_CANNOT_IDENTIFY)
            return

        outcome, pending = claim_pending_upload(
            user_id, conversation_id, token, choice
        )
        logger.info(
            "UPLOAD CHOICE outcome=%s requested_scope=%s",
            outcome,
            choice if choice in VALID_UPLOAD_SCOPES or choice == CHOICE_CANCEL else "invalid",
        )

        if outcome == "gone":
            await turn_context.send_activity(MSG_CHOICE_GONE)
            return
        if outcome == "expired":
            await turn_context.send_activity(MSG_CHOICE_EXPIRED)
            return
        if outcome == "stale":
            await turn_context.send_activity(MSG_CHOICE_STALE)
            return
        if outcome == "busy":
            await turn_context.send_activity(MSG_CHOICE_BUSY)
            return
        if outcome == "forbidden":
            await turn_context.send_activity(MSG_CHOICE_FORBIDDEN)
            return
        if outcome == "invalid":
            await turn_context.send_activity(MSG_CHOICE_INVALID)
            return
        if outcome == "cancelled":
            await turn_context.send_activity(MSG_CHOICE_CANCELLED)
            return

        # outcome == "claimed": this request owns the upload
        loop = asyncio.get_running_loop()
        payload = bytes(pending.data)
        try:
            result = await loop.run_in_executor(
                None,
                call_rag_upload,
                payload,
                pending.file_name,
                user_id,
                user_name,
                conversation_id,
                choice,
            )
        except RagError as error:
            release_pending_upload(pending)
            await turn_context.send_activity(
                f"I could not store {pending.file_name}: {error} "
                "You can choose again before this choice expires, or attach the file again."
            )
            return
        except Exception:
            logger.error("UPLOAD CHOICE unexpected upload failure")
            release_pending_upload(pending)
            await turn_context.send_activity(
                f"I could not store {pending.file_name}. "
                "You can choose again before this choice expires, or attach the file again."
            )
            return

        original_text = pending.original_text
        file_name = pending.file_name
        finish_pending_upload(pending)
        await turn_context.send_activity(
            describe_admin_upload(result, file_name, choice)
        )

        # The question that came with the file is answered once, now
        if original_text:
            await self._answer_question(
                turn_context, original_text, user_id, user_name, conversation_id
            )


bot = SupportBot()


async def on_error(turn_context: TurnContext, error: Exception):
    logger.error("GLOBAL ERROR", exc_info=(type(error), error, error.__traceback__))

    try:
        await turn_context.send_activity("Sorry, an internal error occurred.")
    except Exception:
        pass


adapter.on_turn_error = on_error

###############################################################################
# HTTP ENDPOINTS
###############################################################################


async def messages(req: web.Request):
    """Bot Framework / Teams endpoint."""
    try:
        return await adapter.process(req, bot)
    except Exception:
        logger.exception("MESSAGES ENDPOINT ERROR")
        return web.Response(text="Unauthorized or internal error", status=500)


async def messages_get(req: web.Request):
    return web.Response(text="Bot endpoint is live!", status=200)


async def chat(req: web.Request):
    """Web chat endpoint. Body: {"message": "..."}  ->  {"reply": "..."}

    Anonymous on purpose: there is no signed-in user here, so no memory and no
    file upload. Never accept a user_id from the browser, anyone could claim
    to be an admin.
    """
    try:
        data = await req.json()
    except Exception:
        return web.json_response({"error": "Invalid JSON body"}, status=400)

    message = (data.get("message") or "").strip() if isinstance(data, dict) else ""

    if not message:
        return web.json_response({"error": "Empty message"}, status=400)

    try:
        reply = await ask_rag(message)
    except RagError as error:
        reply = str(error)
    return web.json_response({"reply": reply})


async def home(req: web.Request):
    return web.Response(text=f"{BOT_NAME} is running!", status=200)


async def health(req: web.Request):
    return web.json_response({"status": "ok", "bot": BOT_NAME})


###############################################################################
# CORS (needed so a browser frontend on another domain can call /api/chat)
###############################################################################


@web.middleware
async def cors_middleware(request: web.Request, handler):
    if request.method == "OPTIONS":
        response = web.Response(status=204)
    else:
        response = await handler(request)

    response.headers["Access-Control-Allow-Origin"] = ALLOWED_ORIGINS
    response.headers["Access-Control-Allow-Headers"] = "Content-Type"
    response.headers["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS"
    return response


###############################################################################
# WEB APP
###############################################################################

app = web.Application(middlewares=[cors_middleware, aiohttp_error_middleware])

app.router.add_post("/api/messages", messages)
app.router.add_get("/api/messages", messages_get)
app.router.add_post("/api/chat", chat)
app.router.add_options("/api/chat", chat)
app.router.add_get("/health", health)
app.router.add_get("/", home)

###############################################################################
# MAIN
###############################################################################

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8000))
    logger.info("STARTING WEB SERVER ON PORT %s", port)
    web.run_app(app, host="0.0.0.0", port=port)