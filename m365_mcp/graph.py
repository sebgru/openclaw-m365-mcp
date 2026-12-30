"""Restricted Microsoft Graph mail client. This module never sends mail."""

from __future__ import annotations

import contextvars
import datetime
import functools
import json
import logging
import math
import re
import time
from email.utils import parsedate_to_datetime
from typing import Protocol
from urllib.parse import quote

import httpx

from .auth import LoginRequired, TokenRefused

# httpx logs URLs at INFO and httpcore can log request headers at DEBUG.
# Suppress only these libraries' records in the current Graph request context;
# other threads and unrelated HTTP traffic retain their normal logging.
_graph_request = contextvars.ContextVar("graph_request", default=False)


class _PrivateGraphLogFilter(logging.Filter):
    def filter(self, record: logging.LogRecord) -> bool:
        return not _graph_request.get()


for _logger_name in (
    "httpx",
    "httpcore.connection",
    "httpcore.http11",
    "httpcore.http2",
    "httpcore.proxy",
    "httpcore.socks",
):
    logging.getLogger(_logger_name).addFilter(_PrivateGraphLogFilter())


def _private_logs(function):
    @functools.wraps(function)
    def wrapped(*args, **kwargs):
        context = _graph_request.set(True)
        try:
            return function(*args, **kwargs)
        finally:
            _graph_request.reset(context)

    return wrapped


class TokenProvider(Protocol):
    def get_token(self) -> str: ...


class GraphError(Exception):
    """A safe, non-sensitive Graph client error."""


class DraftOutcomeUnknown(GraphError):
    """A draft may have been created; check Drafts before trying again."""


_BASE = "https://graph.microsoft.com"
_MESSAGES = "/v1.0/me/messages"
_ID = re.compile(r"[A-Za-z0-9_+=-]{1,512}\Z")
_ROUTE = re.compile(r"/v1\.0/me/messages/([A-Za-z0-9_+-]|%3D|%2B){1,1536}(?:/createReply)?\Z")
_EMAIL = re.compile(r"[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+\Z")
_SELECT = "id,subject,from,toRecipients,ccRecipients,receivedDateTime,isRead,bodyPreview"
_MAX_RESPONSE = 2_000_000
_MAX_BODY = 100_000
_MAX_RECIPIENTS = 50


def _id_segment(message_id: str) -> str:
    if not isinstance(message_id, str) or not _ID.fullmatch(message_id):
        raise GraphError("Invalid message ID.")
    return quote(message_id, safe="-_")


def _text(value: str, limit: int, *, single_line: bool = False) -> str:
    if (
        not isinstance(value, str)
        or len(value) > limit
        or (single_line and ("\r" in value or "\n" in value))
    ):
        raise GraphError("Invalid text value.")
    return value


def _recipients(addresses: list[str] | tuple[str, ...]) -> list[dict]:
    if not isinstance(addresses, (list, tuple)) or len(addresses) > _MAX_RECIPIENTS:
        raise GraphError("Invalid recipients.")
    result = []
    for address in addresses:
        if not isinstance(address, str) or len(address) > 254 or not _EMAIL.fullmatch(address):
            raise GraphError("Invalid recipients.")
        local, domain = address.rsplit("@", 1)
        if len(local) > 64 or local.startswith(".") or local.endswith(".") or ".." in local:
            raise GraphError("Invalid recipients.")
        if any(
            not label or len(label) > 63 or label.startswith("-") or label.endswith("-")
            for label in domain.split(".")
        ):
            raise GraphError("Invalid recipients.")
        result.append({"emailAddress": {"address": address}})
    return result


def _retry_delay(value: str) -> float:
    try:
        delay = float(value)
    except ValueError:
        try:
            date = parsedate_to_datetime(value)
            if date.tzinfo is None:
                return 0
            delay = (date - datetime.datetime.now(datetime.UTC)).total_seconds()
        except (ValueError, TypeError, OverflowError):
            return 0
    return min(max(delay, 0), 5) if math.isfinite(delay) else 0


class GraphClient:
    """Four Graph mail operations; transport is injectable for offline testing."""

    def __init__(
        self, token_provider: TokenProvider, *, transport: httpx.BaseTransport | None = None
    ):
        self._token_provider = token_provider
        self._transport = transport

    @_private_logs
    def _request(
        self, method: str, route: str, *, params: dict | None = None, payload: dict | None = None
    ) -> dict:
        # Check the whole route before obtaining credentials or opening a connection.
        valid = (route == _MESSAGES and method in {"GET", "POST"}) or (
            bool(_ROUTE.fullmatch(route))
            and (
                (method == "GET" and not route.endswith("/createReply"))
                or (method == "POST" and route.endswith("/createReply"))
            )
        )
        if not valid:
            raise GraphError("Operation not permitted.")
        try:
            token = self._token_provider.get_token()
        except (LoginRequired, TokenRefused):
            raise
        except Exception:
            raise GraphError("Authentication unavailable.") from None
        headers = {
            "Authorization": f"Bearer {token}",
            "Prefer": 'IdType="ImmutableId", outlook.body-content-type="text"',
        }
        try:
            with httpx.Client(
                transport=self._transport,
                trust_env=False,
                follow_redirects=False,
                timeout=httpx.Timeout(20.0, connect=5.0),
            ) as client:
                for attempt in range(3):
                    with client.stream(
                        method, _BASE + route, headers=headers, params=params, json=payload
                    ) as response:
                        status = response.status_code
                        if method == "GET" and status in {429, 503} and attempt < 2:
                            delay = _retry_delay(response.headers.get("Retry-After", "0"))
                            time.sleep(delay)
                            continue
                        if method == "POST" and (status >= 500 or 300 <= status < 400):
                            raise DraftOutcomeUnknown(
                                "Draft outcome unknown; check Drafts before retrying."
                            )
                        if not 200 <= status < 300:
                            raise GraphError(
                                {
                                    401: "Authentication required.",
                                    403: "Access denied.",
                                    404: "Message not found.",
                                    429: "Service throttled; try later.",
                                }.get(status, "Graph request failed.")
                            )
                        chunks = bytearray()
                        for chunk in response.iter_bytes():
                            chunks.extend(chunk)
                            if len(chunks) > _MAX_RESPONSE:
                                if method == "POST":
                                    raise DraftOutcomeUnknown(
                                        "Draft outcome unknown; check Drafts before retrying."
                                    )
                                raise GraphError("Graph response too large.")
                        try:
                            data = json.loads(chunks)
                        except (ValueError, UnicodeDecodeError):
                            if method == "POST":
                                raise DraftOutcomeUnknown(
                                    "Draft outcome unknown; check Drafts before retrying."
                                ) from None
                            raise GraphError("Invalid Graph response.") from None
                        if not isinstance(data, dict):
                            if method == "POST":
                                raise DraftOutcomeUnknown(
                                    "Draft outcome unknown; check Drafts before retrying."
                                )
                            raise GraphError("Invalid Graph response.")
                        return data
        except httpx.HTTPError:
            if method == "POST":
                raise DraftOutcomeUnknown(
                    "Draft outcome unknown; check Drafts before retrying."
                ) from None
            raise GraphError("Graph connection failed.") from None
        raise GraphError("Graph request failed.")

    def search_messages(
        self, *, query: str | None = None, field: str = "all", top: int = 25
    ) -> dict:
        if (
            type(top) is not int
            or not 1 <= top <= 50
            or field not in {"all", "from", "subject", "body"}
        ):
            raise GraphError("Invalid search parameters.")
        params = {"$select": _SELECT, "$top": str(top)}
        if query is not None:
            # Restrict KQL metacharacters rather than accepting caller-authored KQL.
            if (
                not isinstance(query, str)
                or not re.fullmatch(r"[\w @.\-]{1,256}", query)
                or not query.strip()
            ):
                raise GraphError("Invalid search parameters.")
            params["$search"] = '"' + ("" if field == "all" else field + ":") + query + '"'
        elif field != "all":
            raise GraphError("Invalid search parameters.")
        data = self._request("GET", _MESSAGES, params=params)
        if not isinstance(data.get("value"), list):
            raise GraphError("Invalid Graph response.")
        return {"messages": data["value"], "has_more": bool(data.get("@odata.nextLink"))}

    def read_message(self, message_id: str) -> dict:
        data = self._request(
            "GET", _MESSAGES + "/" + _id_segment(message_id), params={"$select": _SELECT + ",body"}
        )
        body = data.get("body")
        if (
            not isinstance(body, dict)
            or str(body.get("contentType", "")).lower() != "text"
            or not isinstance(body.get("content"), str)
        ):
            raise GraphError("Invalid Graph response.")
        content = body["content"]
        data["body"] = content[:_MAX_BODY]
        data["truncated"] = len(content) > _MAX_BODY
        return data

    def create_draft(
        self,
        *,
        to: list[str],
        subject: str,
        body: str,
        cc: list[str] | None = None,
        bcc: list[str] | None = None,
    ) -> dict:
        recipients = [
            _recipients(to),
            _recipients(cc if cc is not None else []),
            _recipients(bcc if bcc is not None else []),
        ]
        if not recipients[0] or sum(map(len, recipients)) > _MAX_RECIPIENTS:
            raise GraphError("Invalid recipients.")
        payload = {
            "toRecipients": recipients[0],
            "ccRecipients": recipients[1],
            "bccRecipients": recipients[2],
            "subject": _text(subject, 998, single_line=True),
            "body": {"contentType": "Text", "content": _text(body, _MAX_BODY)},
        }
        return self._request("POST", _MESSAGES, payload=payload)

    def create_reply_draft(self, message_id: str, *, comment: str) -> dict:
        return self._request(
            "POST",
            _MESSAGES + "/" + _id_segment(message_id) + "/createReply",
            payload={"comment": _text(comment, _MAX_BODY)},
        )
