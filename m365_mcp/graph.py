"""Restricted Microsoft Graph client. It never sends mail; events can invite one pinned address."""

from __future__ import annotations

import contextvars
import datetime
import functools
import json
import logging
import math
import re
import time
import uuid
from email.utils import parsedate_to_datetime
from typing import Protocol
from urllib.parse import quote, unquote
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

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


class WriteOutcomeUnknown(GraphError):
    """A non-draft write may have succeeded; inspect before retrying."""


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
_CONTACT_PAGE = 100
_CONTACT_PAGES = 10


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
    """Allowlisted Graph operations; transport is injectable for offline testing."""

    def __init__(
        self,
        token_provider: TokenProvider,
        *,
        transport: httpx.BaseTransport | None = None,
        invitee_address: str | None = None,
        shared_contacts_mailbox: str | None = None,
    ):
        self._token_provider = token_provider
        self._transport = transport
        for address in (invitee_address, shared_contacts_mailbox):
            if address is not None:
                _recipients([address])
        self._invitee_address = invitee_address
        self._shared_contacts_mailbox = shared_contacts_mailbox

    @_private_logs
    def _request(
        self,
        method: str,
        route: str,
        *,
        params: dict | None = None,
        payload: dict | None = None,
        timezone: str | None = None,
    ) -> dict:
        # Check the whole route before obtaining credentials or opening a connection.
        valid = (route == _MESSAGES and method in {"GET", "POST"}) or (
            bool(_ROUTE.fullmatch(route))
            and (
                (method == "GET" and not route.endswith("/createReply"))
                or (method == "POST" and route.endswith("/createReply"))
            )
        )
        segment = r"(?:[A-Za-z0-9_-]|%2B|%3D){1,1536}"
        address = r"(?:[A-Za-z0-9.!_-]|%[0-9A-F]{2}){1,762}"
        shared = (
            "/v1.0/users/" + quote(self._shared_contacts_mailbox, safe="") + "/contacts"
            if self._shared_contacts_mailbox
            else None
        )
        task_route = r"/v1\.0/me/todo/lists/" + segment + r"/tasks"
        shared_calendar = False
        match = re.fullmatch(r"/v1\.0/users/" + address + r"/calendarView", route)
        if match:
            encoded = route[len("/v1.0/users/") : -len("/calendarView")]
            decoded = unquote(encoded)
            try:
                _recipients([decoded])
                shared_calendar = quote(decoded, safe="") == encoded
            except GraphError:
                pass
        valid |= method == "GET" and (
            route in {"/v1.0/me/calendarView", "/v1.0/me/contacts", "/v1.0/me/todo/lists"}
            or route == shared
            or shared_calendar
            or bool(re.fullmatch(task_route, route))
        )
        valid |= method == "POST" and (
            route == "/v1.0/me/events" or bool(re.fullmatch(task_route, route))
        )
        valid |= (
            method == "PATCH"
            and bool(re.fullmatch(task_route + "/" + segment, route))
            and payload == {"status": "completed"}
        )
        if valid and method == "POST" and route == "/v1.0/me/events":
            allowed = {
                "subject",
                "start",
                "end",
                "transactionId",
                "isAllDay",
                "location",
                "body",
                "isReminderOn",
                "reminderMinutesBeforeStart",
                "attendees",
            }
            valid = isinstance(payload, dict) and set(payload) <= allowed
            if valid and "attendees" in payload:
                valid = bool(self._invitee_address) and payload["attendees"] == [
                    {"emailAddress": {"address": self._invitee_address}, "type": "required"}
                ]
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
        if timezone is not None:
            _timezone(timezone)
            headers["Prefer"] += f', outlook.timezone="{timezone}"'
        is_draft = method == "POST" and (route == _MESSAGES or route.endswith("/createReply"))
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
                        if is_draft and (status >= 500 or 300 <= status < 400):
                            raise DraftOutcomeUnknown(
                                "Draft outcome unknown; check Drafts before retrying."
                            )
                        if (
                            method in {"POST", "PATCH"}
                            and not is_draft
                            and (status >= 500 or 300 <= status < 400)
                        ):
                            raise WriteOutcomeUnknown(
                                "Write outcome unknown; inspect before trying again."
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
                        if status == 204:
                            return {}
                        chunks = bytearray()
                        for chunk in response.iter_bytes():
                            chunks.extend(chunk)
                            if len(chunks) > _MAX_RESPONSE:
                                if is_draft:
                                    raise DraftOutcomeUnknown(
                                        "Draft outcome unknown; check Drafts before retrying."
                                    )
                                if method in {"POST", "PATCH"}:
                                    raise WriteOutcomeUnknown(
                                        "Write outcome unknown; inspect before trying again."
                                    )
                                raise GraphError("Graph response too large.")
                        try:
                            data = json.loads(chunks)
                        except (ValueError, UnicodeDecodeError):
                            if is_draft:
                                raise DraftOutcomeUnknown(
                                    "Draft outcome unknown; check Drafts before retrying."
                                ) from None
                            if method in {"POST", "PATCH"}:
                                raise WriteOutcomeUnknown(
                                    "Write outcome unknown; inspect before trying again."
                                ) from None
                            raise GraphError("Invalid Graph response.") from None
                        if not isinstance(data, dict):
                            if is_draft:
                                raise DraftOutcomeUnknown(
                                    "Draft outcome unknown; check Drafts before retrying."
                                )
                            if method in {"POST", "PATCH"}:
                                raise WriteOutcomeUnknown(
                                    "Write outcome unknown; inspect before trying again."
                                )
                            raise GraphError("Invalid Graph response.")
                        return data
        except httpx.HTTPError:
            if is_draft:
                raise DraftOutcomeUnknown(
                    "Draft outcome unknown; check Drafts before retrying."
                ) from None
            if method in {"POST", "PATCH"}:
                raise WriteOutcomeUnknown(
                    "Write outcome unknown; inspect before trying again."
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

    def calendar_events(self, start, end, owner_email=None, timezone="Europe/Berlin", top=25):
        _range(start, end)
        _timezone(timezone)
        route = "/v1.0/me/calendarView"
        if owner_email is not None:
            _recipients([owner_email])
            route = "/v1.0/users/" + quote(owner_email, safe="") + "/calendarView"
        return _page(
            self._request(
                "GET",
                route,
                params={
                    "startDateTime": _calendar_boundary(start, timezone),
                    "endDateTime": _calendar_boundary(end, timezone),
                    "$top": _top(top),
                    "$orderby": "start/dateTime",
                    "$select": (
                        "id,subject,start,end,isAllDay,location,bodyPreview,organizer,attendees"
                    ),
                },
                timezone=timezone,
            ),
            "events",
        )

    def create_event(
        self,
        title,
        start,
        end,
        transaction_id,
        timezone="Europe/Berlin",
        all_day=False,
        location="",
        notes="",
        reminder_minutes=None,
        invite=False,
    ):
        _range(start, end)
        _timezone(timezone)
        # Graph dateTimeTimeZone expects a local date-time, without an offset.
        local_start = _local_datetime(start, timezone)
        local_end = _local_datetime(end, timezone)
        if all_day and (
            local_start.time() != datetime.time() or local_end.time() != datetime.time()
        ):
            raise GraphError("All-day event boundaries must be midnight.")
        start, end = local_start.isoformat(), local_end.isoformat()
        if (
            not _text(title, 255, single_line=True).strip()
            or type(all_day) is not bool
            or type(invite) is not bool
        ):
            raise GraphError("Invalid event parameters.")
        try:
            if (
                not isinstance(transaction_id, str)
                or str(uuid.UUID(transaction_id)) != transaction_id.lower()
            ):
                raise ValueError
        except (ValueError, AttributeError):
            raise GraphError("Invalid transaction ID.") from None
        payload = {
            "subject": title,
            "start": {"dateTime": start, "timeZone": timezone},
            "end": {"dateTime": end, "timeZone": timezone},
            "transactionId": transaction_id,
            "isAllDay": all_day,
            "location": {"displayName": _text(location, 255, single_line=True)},
            "body": {"contentType": "Text", "content": _text(notes, _MAX_BODY)},
        }
        if reminder_minutes is not None:
            if type(reminder_minutes) is not int or not 0 <= reminder_minutes <= 40320:
                raise GraphError("Invalid reminder.")
            payload.update({"isReminderOn": True, "reminderMinutesBeforeStart": reminder_minutes})
        if invite:
            if not self._invitee_address:
                raise GraphError("Invitee not configured.")
            payload["attendees"] = [
                {"emailAddress": {"address": self._invitee_address}, "type": "required"}
            ]
        return self._request("POST", "/v1.0/me/events", payload=payload)

    def list_contacts(self, query=None, shared=False, top=25):
        if type(shared) is not bool:
            raise GraphError("Invalid contacts parameters.")
        route = "/v1.0/me/contacts"
        if shared:
            if not self._shared_contacts_mailbox:
                raise GraphError("Shared contacts not configured.")
            route = "/v1.0/users/" + quote(self._shared_contacts_mailbox, safe="") + "/contacts"
        limit = int(_top(top))
        params = {
            "$select": "id,displayName,emailAddresses,homePhones,mobilePhone,businessPhones",
            "$orderby": "displayName",
        }
        if query is None:
            return _page(
                self._request("GET", route, params=params | {"$top": str(limit)}), "contacts"
            )
        if (
            not isinstance(query, str)
            or not re.fullmatch(r"[\w @.\-]{1,256}", query)
            or not query.strip()
        ):
            raise GraphError("Invalid contacts query.")
        # Graph does not document general contact search, so filter locally over a
        # bounded number of pages. Offsets are ours; nextLink is never followed.
        needle = query.strip().casefold()
        matches = []
        more = False
        for number in range(_CONTACT_PAGES):
            page = _page(
                self._request(
                    "GET",
                    route,
                    params=params
                    | {"$top": str(_CONTACT_PAGE), "$skip": str(number * _CONTACT_PAGE)},
                ),
                "contacts",
            )
            matches += [item for item in page["contacts"] if _contact_matches(item, needle)]
            more = page["has_more"]
            if not more or len(matches) > limit:
                break
        return {"contacts": matches[:limit], "has_more": more or len(matches) > limit}

    def list_task_lists(self, top=25):
        return _page(
            self._request("GET", "/v1.0/me/todo/lists", params={"$top": _top(top)}), "lists"
        )

    def list_tasks(self, list_id, completed=False, top=25):
        if type(completed) is not bool:
            raise GraphError("Invalid task parameters.")
        route = "/v1.0/me/todo/lists/" + _id_segment(list_id) + "/tasks"
        params = {
            "$top": _top(top),
            "$filter": "status eq 'completed'" if completed else "status ne 'completed'",
        }
        return _page(self._request("GET", route, params=params), "tasks")

    def add_task(self, list_id, title):
        if not _text(title, 255, single_line=True).strip():
            raise GraphError("Invalid task title.")
        return self._request(
            "POST",
            "/v1.0/me/todo/lists/" + _id_segment(list_id) + "/tasks",
            payload={"title": title},
        )

    def complete_task(self, list_id, task_id):
        route = "/v1.0/me/todo/lists/" + _id_segment(list_id) + "/tasks/" + _id_segment(task_id)
        return self._request("PATCH", route, payload={"status": "completed"})


def _timezone(value):
    if not isinstance(value, str) or not re.fullmatch(r"[A-Za-z_+/-]{1,100}", value):
        raise GraphError("Invalid timezone.")
    try:
        ZoneInfo(value)
    except (ZoneInfoNotFoundError, ValueError):
        raise GraphError("Invalid timezone.") from None


def _range(start, end):
    try:
        if not isinstance(start, str) or not isinstance(end, str):
            raise ValueError
        a, b = (datetime.datetime.fromisoformat(x.replace("Z", "+00:00")) for x in (start, end))
        if (a.tzinfo is None) != (b.tzinfo is None) or not datetime.timedelta(
            0
        ) < b - a <= datetime.timedelta(days=366):
            raise ValueError
    except (ValueError, TypeError, OverflowError):
        raise GraphError("Invalid date range.") from None


def _top(top):
    if type(top) is not int or not 1 <= top <= 100:
        raise GraphError("Invalid limit.")
    return str(top)


def _page(data, key):
    if not isinstance(data.get("value"), list):
        raise GraphError("Invalid Graph response.")
    return {key: data["value"], "has_more": bool(data.get("@odata.nextLink"))}


def _contact_matches(item, needle):
    """Match contact values only, never field names or the opaque ID."""
    if not isinstance(item, dict):
        return False
    values = [item.get("displayName"), item.get("mobilePhone")]
    for field in ("homePhones", "businessPhones"):
        values += item.get(field) or []
    for email in item.get("emailAddresses") or []:
        if isinstance(email, dict):
            values += [email.get("name"), email.get("address")]
    return any(isinstance(value, str) and needle in value.casefold() for value in values)


def _calendar_boundary(value, timezone):
    parsed = datetime.datetime.fromisoformat(value.replace("Z", "+00:00"))
    if parsed.tzinfo is None:
        parsed = _local_datetime(value, timezone).replace(tzinfo=ZoneInfo(timezone))
    return parsed.isoformat()


def _local_datetime(value, timezone):
    try:
        parsed = datetime.datetime.fromisoformat(value.replace("Z", "+00:00"))
        if parsed.tzinfo is not None:
            raise ValueError
        zone = ZoneInfo(timezone)
        first = parsed.replace(tzinfo=zone, fold=0)
        second = parsed.replace(tzinfo=zone, fold=1)
        if first.utcoffset() != second.utcoffset():
            raise ValueError  # Ambiguous or nonexistent local time at a DST transition.
        return parsed
    except (ValueError, TypeError, AttributeError):
        raise GraphError("Invalid or ambiguous local date-time.") from None
