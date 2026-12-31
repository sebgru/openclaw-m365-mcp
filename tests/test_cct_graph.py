import json

import httpx
import pytest

from m365_mcp.graph import GraphClient, GraphError


class Token:
    def get_token(self):
        return "secret"


def test_operations_and_pinned_addresses():
    seen = []

    def handler(request):
        seen.append(request)
        return httpx.Response(200, json={"value": [], "id": "ok"})

    c = GraphClient(
        Token(),
        transport=httpx.MockTransport(handler),
        invitee_address="invite@example.com",
    )
    assert (
        c.calendar_events(
            "2026-01-01T00:00:00", "2026-01-02T00:00:00", owner_email="other@example.com"
        )["events"]
        == []
    )
    c.create_event(
        "Meeting",
        "2026-01-01T00:00:00",
        "2026-01-02T00:00:00",
        "c2a887f8-8846-450d-8772-e41db039d8bc",
        invite=True,
    )
    assert (
        json.loads(seen[-1].content)["attendees"][0]["emailAddress"]["address"]
        == "invite@example.com"
    )
    c.list_contacts(owner_email="shared@example.com")
    assert seen[-1].url.raw_path.startswith(b"/v1.0/users/shared%40example.com/contacts")
    c.list_task_lists()
    c.list_tasks("A+B=")
    assert b"A%2BB%3D" in seen[-1].url.raw_path
    c.add_task("list", "title")
    c.complete_task("list", "task")
    assert json.loads(seen[-1].content) == {"status": "completed"}


@pytest.mark.parametrize(
    "method,route,payload",
    [
        ("PATCH", "/v1.0/me/todo/lists/a/tasks/b", {"status": "completed", "title": "x"}),
        ("DELETE", "/v1.0/me/todo/lists/a/tasks/b", None),
        ("GET", "/v1.0/users/evil%40example.com/contacts", None),
        ("GET", "/v1.0/users/a%2Fb/calendarView", None),
        ("GET", "/v1.0/users/a%2Fb/contacts", None),
        ("GET", "/v1.0/users/a%40example.com/messages", None),
        ("POST", "/v1.0/users/a%40example.com/contacts", {}),
        ("PATCH", "/v1.0/users/a%40example.com/contacts", {}),
        ("DELETE", "/v1.0/users/a%40example.com/contacts", None),
        ("POST", "/v1.0/me/events/a/send", None),
    ],
)
def test_disallowed(method, route, payload):
    c = GraphClient(
        Token(),
        transport=httpx.MockTransport(lambda _: pytest.fail("connected")),
    )
    with pytest.raises(GraphError):
        c._request(method, route, payload=payload)


@pytest.mark.parametrize(
    "action",
    [
        lambda c: c.calendar_events("bad", "2026-01-01"),
        lambda c: c.calendar_events("2026-01-01", "2028-01-01"),
        lambda c: c.calendar_events("2026-01-01", "2026-01-02", owner_email="bad/path"),
        lambda c: c.calendar_events("2026-01-01", "2026-01-02", timezone='bad"'),
        lambda c: c.list_contacts(owner_email="bad/path"),
        lambda c: c.list_contacts(query='" OR x'),
        lambda c: c.list_tasks("../bad"),
        lambda c: c.list_task_lists(top=True),
        lambda c: c.add_task("id", "\n"),
        lambda c: c.create_event("x", "2026-01-01", "2026-01-02", "invalid"),
        lambda c: c.create_event(
            "x", "2026-01-01", "2026-01-02", "c2a887f8-8846-450d-8772-e41db039d8bc", invite=True
        ),
    ],
)
def test_invalid_inputs(action):
    with pytest.raises(GraphError):
        action(
            GraphClient(Token(), transport=httpx.MockTransport(lambda _: pytest.fail("connected")))
        )


@pytest.mark.parametrize("method", ["post", "patch"])
def test_writes_are_not_retried(method):
    calls = []

    def handler(request):
        calls.append(request)
        raise httpx.ReadTimeout("sensitive", request=request)

    c = GraphClient(Token(), transport=httpx.MockTransport(handler))
    with pytest.raises(GraphError) as error:
        c.add_task("list", "title") if method == "post" else c.complete_task("list", "task")
    assert len(calls) == 1
    assert "sensitive" not in str(error.value)


def test_event_boundary_rejects_attendee_and_feature_injection():
    c = GraphClient(
        Token(),
        invitee_address="invite@example.com",
        transport=httpx.MockTransport(lambda _: pytest.fail("connected")),
    )
    for payload in (
        {"attendees": [{"emailAddress": {"address": "other@example.com"}, "type": "required"}]},
        {"isOnlineMeeting": True},
        {"recurrence": {}},
    ):
        with pytest.raises(GraphError):
            c._request("POST", "/v1.0/me/events", payload=payload)


def test_calendar_fixed_select_and_local_boundaries():
    requests = []
    c = GraphClient(
        Token(),
        transport=httpx.MockTransport(
            lambda request: (requests.append(request), httpx.Response(200, json={"value": []}))[1]
        ),
    )
    c.calendar_events("2026-01-01T10:00:00", "2026-01-01T11:00:00")
    assert requests[0].url.params["startDateTime"].endswith("+01:00")
    assert requests[0].url.params["$orderby"] == "start/dateTime"
    assert (
        requests[0].url.params["$select"]
        == "id,subject,start,end,isAllDay,location,bodyPreview,organizer,attendees"
    )


def test_event_offset_is_rejected():
    c = GraphClient(Token(), transport=httpx.MockTransport(lambda _: pytest.fail("connected")))
    with pytest.raises(GraphError):
        c.create_event(
            "x",
            "2026-01-01T10:00:00Z",
            "2026-01-01T11:00:00Z",
            "c2a887f8-8846-450d-8772-e41db039d8bc",
        )


def test_contact_search_covers_later_pages_without_following_next_link():
    seen = []

    def handler(request):
        seen.append(request)
        if request.url.params["$skip"] == "0":
            return httpx.Response(
                200,
                json={
                    "value": [{"displayName": "Other", "mobilePhone": "123"}],
                    "@odata.nextLink": "https://example.com/next",
                },
            )
        return httpx.Response(200, json={"value": [{"displayName": "Example"}]})

    c = GraphClient(Token(), transport=httpx.MockTransport(handler))
    assert c.list_contacts(query="example") == {
        "contacts": [{"displayName": "Example"}],
        "has_more": False,
    }
    assert [r.url.params["$skip"] for r in seen] == ["0", "100"]
    assert all(r.url.host == "graph.microsoft.com" for r in seen)
    assert c.list_contacts(query="phone")["contacts"] == []  # Field names never match.


def test_contact_search_is_bounded():
    seen = []

    def handler(request):
        seen.append(request)
        return httpx.Response(
            200,
            json={
                "value": [
                    {"displayName": "Other", "emailAddresses": [{"address": "a@example.com"}]}
                ],
                "@odata.nextLink": "https://example.com/next",
            },
        )

    c = GraphClient(Token(), transport=httpx.MockTransport(handler))
    assert c.list_contacts(query="absent") == {"contacts": [], "has_more": True}
    assert len(seen) == 10
    seen.clear()
    found = c.list_contacts(query="a@example.com", top=1)
    assert len(found["contacts"]) == 1 and found["has_more"] and len(seen) == 2


def test_all_day_and_dst_boundaries_fail_closed():
    c = GraphClient(Token(), transport=httpx.MockTransport(lambda _: pytest.fail("connected")))
    transaction = "c2a887f8-8846-450d-8772-e41db039d8bc"
    with pytest.raises(GraphError):
        c.create_event("x", "2026-01-01T10:00", "2026-01-02T00:00", transaction, all_day=True)
    with pytest.raises(GraphError):
        c.calendar_events("2026-03-29T02:30", "2026-03-29T03:30")
    with pytest.raises(GraphError):
        c.create_event("x", "2026-10-25T02:30", "2026-10-25T03:30", transaction)
