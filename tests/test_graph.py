import json

import httpx
import pytest

from m365_mcp.graph import DraftOutcomeUnknown, GraphClient, GraphError


class Token:
    def get_token(self):
        return "secret-token"


def client(handler):
    return GraphClient(Token(), transport=httpx.MockTransport(handler))


def test_search_first_page_and_fixed_headers():
    seen = []

    def handler(request):
        seen.append(request)
        return httpx.Response(
            200, json={"value": [{"id": "a"}], "@odata.nextLink": "https://example.com"}
        )

    result = client(handler).search_messages(query="example.com", field="from", top=5)
    assert result == {"messages": [{"id": "a"}], "has_more": True}
    request = seen[0]
    assert str(request.url).startswith("https://graph.microsoft.com/v1.0/me/messages?")
    assert request.url.params["$search"] == '"from:example.com"'
    assert "$filter" not in request.url.params and "$orderby" not in request.url.params
    assert request.headers["prefer"] == 'IdType="ImmutableId", outlook.body-content-type="text"'
    assert len(seen) == 1


@pytest.mark.parametrize(
    "method,path",
    [
        ("POST", "/v1.0/me/messages/id/send"),
        ("DELETE", "/v1.0/me/messages/id"),
        ("POST", "/v1.0/me/messages/id/move"),
        ("PATCH", "/v1.0/me/messages/id"),
        ("GET", "/v1.0/me/messages/id/send"),
        ("GET", "/v1.0/me/messagesx"),
        ("GET", "/v1.0/me/messages/id?x=y"),
        ("GET", "https://graph.microsoft.com/v1.0/me/messages"),
    ],
)
def test_disallowed_routes_never_connect(method, path):
    def fail(_):
        pytest.fail("network called")

    with pytest.raises(GraphError, match="not permitted"):
        client(fail)._request(method, path)


@pytest.mark.parametrize(
    "message_id", ["", "x" * 513, "a/b", "a\\b", "a?b", "a#b", "a%b", "..", "a\nb"]
)
def test_bad_ids_never_connect(message_id):
    with pytest.raises(GraphError):
        client(lambda _: pytest.fail("network called")).read_message(message_id)


def test_read_encodes_id_and_caps_body():
    def handler(request):
        assert request.url.raw_path.startswith(b"/v1.0/me/messages/A%2BB%3D?")
        return httpx.Response(200, json={"body": {"contentType": "text", "content": "x" * 100001}})

    result = client(handler).read_message("A+B=")
    assert len(result["body"]) == 100000
    assert result["truncated"] is True


def test_draft_and_reply():
    requests = []

    def handler(request):
        requests.append(request)
        return httpx.Response(201, json={"id": "draft"})

    graph = client(handler)
    assert graph.create_draft(
        to=["one@example.com"],
        cc=["two@example.com"],
        bcc=["three@example.com"],
        subject="hello",
        body="text",
    ) == {"id": "draft"}
    payload = json.loads(requests[0].content)
    assert payload["body"] == {"contentType": "Text", "content": "text"}
    assert payload["toRecipients"][0]["emailAddress"]["address"] == "one@example.com"
    graph.create_reply_draft("abc=", comment="reply")
    assert json.loads(requests[1].content) == {"comment": "reply"}
    assert requests[1].url.path.endswith("/createReply")


@pytest.mark.parametrize(
    "kwargs",
    [
        dict(to=[], subject="x", body="x"),
        dict(to=["bad\n@example.com"], subject="x", body="x"),
        dict(to=["a@example.com"] * 51, subject="x", body="x"),
        dict(to=["a@example.com"], subject="x\ny", body="x"),
        dict(to=["a@example.com"], subject="x", body="x" * 100001),
    ],
)
def test_invalid_drafts(kwargs):
    with pytest.raises(GraphError):
        client(lambda _: pytest.fail("network called")).create_draft(**kwargs)


@pytest.mark.parametrize("query", ['foo" OR from:secret', "foo\\bar", "bad\nvalue", "", "x" * 257])
def test_search_rejects_query_syntax(query):
    with pytest.raises(GraphError):
        client(lambda _: pytest.fail("network called")).search_messages(query=query)


@pytest.mark.parametrize("top", [0, 51, True, 1.5])
def test_search_bound(top):
    with pytest.raises(GraphError):
        client(lambda _: pytest.fail("network called")).search_messages(top=top)


def test_get_retry_and_no_redirect(monkeypatch):
    delays = []
    monkeypatch.setattr("m365_mcp.graph.time.sleep", delays.append)
    statuses = iter(
        [
            httpx.Response(503, headers={"Retry-After": "100"}),
            httpx.Response(429, headers={"Retry-After": "2"}),
            httpx.Response(200, json={"value": []}),
        ]
    )
    assert client(lambda _: next(statuses)).search_messages()["has_more"] is False
    assert delays == [5, 2]
    calls = []

    def redirect(request):
        calls.append(request)
        return httpx.Response(302, headers={"Location": "https://example.com"})

    with pytest.raises(GraphError):
        client(redirect).search_messages()
    assert len(calls) == 1


@pytest.mark.parametrize("failure", ["timeout", "connection", 500, 503, 302])
def test_post_never_repeated_on_ambiguous_failure(failure):
    calls = []

    def handler(request):
        calls.append(request)
        if failure == "timeout":
            raise httpx.ReadTimeout("sensitive", request=request)
        if failure == "connection":
            raise httpx.ConnectError("sensitive", request=request)
        return httpx.Response(failure, headers={"Location": "https://example.com"})

    with pytest.raises(DraftOutcomeUnknown, match="check Drafts") as exc:
        client(handler).create_reply_draft("secretid", comment="private")
    assert len(calls) == 1
    assert "secret" not in repr(exc.value) and "private" not in repr(exc.value)


def test_post_does_not_retry_throttle(monkeypatch):
    monkeypatch.setattr("m365_mcp.graph.time.sleep", lambda _: None)
    calls = []

    def handler(request):
        calls.append(request)
        return httpx.Response(429) if len(calls) == 1 else httpx.Response(201, json={"id": "x"})

    with pytest.raises(GraphError, match="throttled"):
        client(handler).create_reply_draft("id", comment="hello")
    assert len(calls) == 1


def test_response_limit_and_safe_errors():
    with pytest.raises(GraphError, match="too large"):
        client(lambda _: httpx.Response(200, content=b"x" * 2_000_001)).search_messages()
    with pytest.raises(GraphError) as exc:
        client(
            lambda _: httpx.Response(400, text="secret-token, private subject")
        ).search_messages()
    assert "secret" not in str(exc.value) and "private" not in repr(exc.value)


def test_sensitive_http_logs_suppressed(caplog):
    import logging

    caplog.set_level(logging.DEBUG)

    def handler(request):
        logging.getLogger("httpcore.http11").debug("private-body secret-token")
        return httpx.Response(200, json={"body": {"contentType": "text", "content": "ok"}})

    client(handler).read_message("sensitiveid")
    assert "sensitiveid" not in caplog.text
    assert "private-body" not in caplog.text
    assert "secret-token" not in caplog.text
    logging.getLogger("httpx").info("other traffic")
    assert "other traffic" in caplog.text


def test_retry_after_http_date(monkeypatch):
    from datetime import UTC, datetime, timedelta
    from email.utils import format_datetime

    delays = []
    monkeypatch.setattr("m365_mcp.graph.time.sleep", delays.append)
    calls = []

    def handler(request):
        calls.append(request)
        if len(calls) == 1:
            date = format_datetime(datetime.now(UTC) + timedelta(seconds=60), usegmt=True)
            return httpx.Response(429, headers={"Retry-After": date})
        return httpx.Response(200, json={"value": []})

    client(handler).search_messages()
    assert delays == [5]
