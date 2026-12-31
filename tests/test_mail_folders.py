import json
from urllib.parse import quote

import httpx
import pytest
from test_unit import call, rpc
from test_unit import client as server_client

from m365_mcp.graph import GraphClient, GraphError


class Token:
    def __init__(self):
        self.calls = 0

    def get_token(self):
        self.calls += 1
        return "dummy"


def make(handler):
    token = Token()
    return GraphClient(token, transport=httpx.MockTransport(handler)), token


def link(kind, token="a+b/=="):
    return (
        "https://graph.microsoft.com/v1.0/me/mailFolders('abc')/messages/delta?$"
        + kind
        + "token="
        + quote(token, safe="")
    )


def test_folders_routes_and_parameters():
    requests = []
    graph, _ = make(
        lambda req: (
            requests.append(req) or httpx.Response(200, json={"value": [], "@odata.nextLink": "x"})
        )
    )
    assert graph.list_mail_folders() == {"folders": [], "has_more": True}
    graph.list_mail_folders("ab+==", skip=3, top=5)
    assert requests[0].url.path == "/v1.0/me/mailFolders"
    assert dict(requests[0].url.params) == {
        "$top": "100",
        "includeHiddenFolders": "true",
        "$select": "id,displayName,childFolderCount,totalItemCount",
    }
    assert requests[1].url.raw_path.startswith(b"/v1.0/me/mailFolders/ab%2B%3D%3D/childFolders?")
    assert requests[1].url.params["$skip"] == "3"
    assert requests[1].url.params["$top"] == "5"


def test_delta_initial_and_cursors_and_encoding():
    requests = []

    def handler(req):
        requests.append(req)
        k = "skip" if len(requests) == 1 else "delta"
        return httpx.Response(
            200,
            json={"value": [], "@odata." + ("nextLink" if k == "skip" else "deltaLink"): link(k)},
        )

    graph, _ = make(handler)
    result = graph.mail_folder_delta("abc", page_size=20)
    assert result == {
        "messages": [],
        "cursor": {"kind": "skip", "token": "a+b/=="},
        "complete": False,
    }
    assert requests[0].url.path == "/v1.0/me/mailFolders/abc/messages/delta"
    assert requests[0].url.params["$select"] == (
        "id,subject,from,toRecipients,ccRecipients,bccRecipients,receivedDateTime,"
        "lastModifiedDateTime,conversationId,internetMessageId,internetMessageHeaders,"
        "hasAttachments,body"
    )
    assert (
        requests[0].headers["Prefer"]
        == 'IdType="ImmutableId", outlook.body-content-type="text", odata.maxpagesize=20'
    )
    result = graph.mail_folder_delta("abc", result["cursor"])
    assert result["complete"] and result["cursor"] == {"kind": "delta", "token": "a+b/=="}
    assert dict(requests[1].url.params) == {"$skiptoken": "a+b/=="}
    assert b"%2B" in requests[1].url.raw_path
    graph.mail_folder_delta("abc", result["cursor"])
    assert dict(requests[2].url.params) == {"$deltatoken": "a+b/=="}


@pytest.mark.parametrize(
    "bad",
    [
        "http://graph.microsoft.com/v1.0/me/mailFolders/abc/messages/delta?$skiptoken=x",
        "https://other.example/v1.0/me/mailFolders/abc/messages/delta?$skiptoken=x",
        "https://u@graph.microsoft.com/v1.0/me/mailFolders/abc/messages/delta?$skiptoken=x",
        "https://graph.microsoft.com:443/v1.0/me/mailFolders/abc/messages/delta?$skiptoken=x",
        "https://graph.microsoft.com/v1.0/me/messages/delta?$skiptoken=x",
        link("skip") + "&$skiptoken=x",
        link("delta"),
        link("skip") + "&$deltatoken=x",
    ],
)
def test_bad_links(bad):
    graph, _ = make(lambda _: httpx.Response(200, json={"value": [], "@odata.nextLink": bad}))
    with pytest.raises(GraphError, match="Invalid Graph response"):
        graph.mail_folder_delta("abc")


@pytest.mark.parametrize(
    "links", [{}, {"@odata.nextLink": link("skip"), "@odata.deltaLink": link("delta")}]
)
def test_no_or_both_links(links):
    graph, _ = make(lambda _: httpx.Response(200, json={"value": [], **links}))
    with pytest.raises(GraphError, match="Invalid Graph response"):
        graph.mail_folder_delta("abc")


def test_message_filter_removed_and_truncate():
    messages = [
        {"id": "removed", "@removed": {"reason": "deleted"}},
        {
            "id": "x",
            "body": {"contentType": "text", "content": "a" * 500001},
            "internetMessageHeaders": [
                {"name": "List-Unsubscribe", "value": "secret"},
                {"name": "LIST-ID", "value": "secret"},
                {"name": "Precedence", "value": "bulk"},
                {"name": "auto-submitted", "value": "auto"},
                {"name": "other", "value": "secret"},
            ],
        },
    ]
    graph, _ = make(
        lambda _: httpx.Response(200, json={"value": messages, "@odata.deltaLink": link("delta")})
    )
    out = graph.mail_folder_delta("abc")["messages"]
    assert out[0] == messages[0]
    assert len(out[1]["body"]["content"]) == 500000 and out[1]["body_truncated"] is True
    assert [h["value"] for h in out[1]["internetMessageHeaders"]] == [
        "present",
        "present",
        "bulk",
        "auto",
    ]


@pytest.mark.parametrize(
    "body",
    [None, "x", {"contentType": "html", "content": "x"}, {"contentType": "text", "content": 2}],
)
def test_bad_body(body):
    graph, _ = make(
        lambda _: httpx.Response(
            200, json={"value": [{"id": "x", "body": body}], "@odata.deltaLink": link("delta")}
        )
    )
    with pytest.raises(GraphError, match="Invalid Graph response"):
        graph.mail_folder_delta("abc")


def test_size_and_410():
    graph, _ = make(
        lambda req: httpx.Response(
            200,
            json={
                "value": [{"id": "x", "body": {"contentType": "text", "content": "a" * 2_100_000}}],
                "@odata.deltaLink": link("delta"),
            },
        )
    )
    assert graph.mail_folder_delta("abc")["messages"][0]["body_truncated"]
    with pytest.raises(GraphError, match="Graph response too large"):
        graph.search_messages()
    graph, _ = make(lambda _: httpx.Response(200, content=b"x" * 32_000_001))
    with pytest.raises(GraphError, match="Graph response too large"):
        graph.mail_folder_delta("abc")
    graph, _ = make(lambda _: httpx.Response(410))
    with pytest.raises(GraphError, match="Sync state expired"):
        graph.mail_folder_delta("abc")


@pytest.mark.parametrize(
    "kwargs",
    [
        {"folder_id": "../x"},
        {"folder_id": "a", "page_size": True},
        {"folder_id": "a", "cursor": {}},
        {"folder_id": "a", "cursor": {"kind": "other", "token": "x"}},
        {"folder_id": "a", "cursor": {"kind": "skip", "token": "x y"}},
        {"folder_id": "a", "cursor": {"kind": "skip", "token": "x", "extra": 1}},
    ],
)
def test_invalid_before_auth(kwargs):
    graph, token = make(lambda _: pytest.fail("network"))
    with pytest.raises(GraphError):
        graph.mail_folder_delta(**kwargs)
    assert token.calls == 0


@pytest.mark.parametrize("method", ["POST", "PATCH", "DELETE"])
@pytest.mark.parametrize(
    "route",
    [
        "/v1.0/me/mailFolders",
        "/v1.0/me/mailFolders/abc/childFolders",
        "/v1.0/me/mailFolders/abc/messages",
        "/v1.0/me/mailFolders/abc/messages/delta",
    ],
)
def test_forbid_writes(method, route):
    graph, token = make(lambda _: pytest.fail("network"))
    with pytest.raises(GraphError, match="Operation not permitted"):
        graph._request(method, route)
    assert token.calls == 0


@pytest.mark.parametrize(
    "folder", ["Inbox", "sentitems", "Drafts", "deleteditems", "Archive", "JunkEmail", "a+=="]
)
def test_folder_search(folder):
    requests = []
    graph, _ = make(lambda req: requests.append(req) or httpx.Response(200, json={"value": []}))
    graph.search_messages(folder=folder, query="from:ä/b & it's (ok)")
    assert requests[0].url.path == "/v1.0/me/mailFolders/" + folder + "/messages"
    assert requests[0].url.params["$search"] == '"from:ä/b & it\'s (ok)"'


def test_server_tools_and_wrappers():
    def handler(req):
        data = {"value": []}
        if req.url.path.endswith("/delta"):
            data["@odata.deltaLink"] = link("delta")
        return httpx.Response(200, json=data)

    with server_client(handler) as c:
        names = {t["name"] for t in rpc(c, "tools/list").json()["result"]["tools"]}
        assert {"list_mail_folders", "mail_folder_delta"} <= names
        for name, args in [("list_mail_folders", {}), ("mail_folder_delta", {"folder_id": "abc"})]:
            result = call(c, name, args)
            assert "untrusted_mail_data" in json.loads(result["content"][0]["text"])


@pytest.mark.parametrize(
    "kwargs", [{"parent_id": "../x"}, {"skip": -1}, {"skip": True}, {"top": 101}]
)
def test_invalid_folders_before_auth(kwargs):
    graph, token = make(lambda _: pytest.fail("network"))
    with pytest.raises(GraphError):
        graph.list_mail_folders(**kwargs)
    assert token.calls == 0


def test_delta_retry_and_absent_headers():
    calls = []

    def handler(req):
        calls.append(req)
        if len(calls) == 1:
            return httpx.Response(503)
        return httpx.Response(
            200,
            json={
                "value": [{"id": "x", "body": {"contentType": "Text", "content": "small"}}],
                "@odata.deltaLink": link("delta"),
            },
        )

    graph, _ = make(handler)
    message = graph.mail_folder_delta("abc")["messages"][0]
    assert len(calls) == 2
    assert "internetMessageHeaders" not in message
    assert "body_truncated" not in message


def test_search_bad_folder_before_auth():
    graph, token = make(lambda _: pytest.fail("network"))
    with pytest.raises(GraphError):
        graph.search_messages(folder="../inbox")
    assert token.calls == 0


@pytest.mark.parametrize("removed", [False, True])
@pytest.mark.parametrize("bad_id", [None, "", 42, False])
def test_delta_rejects_bad_ids(removed, bad_id):
    row = {"@removed": {"reason": "deleted"}} if removed else {}
    if bad_id is not None:
        row["id"] = bad_id
    graph, _ = make(
        lambda _: httpx.Response(200, json={"value": [row], "@odata.deltaLink": link("delta")})
    )
    with pytest.raises(GraphError, match="Invalid Graph response"):
        graph.mail_folder_delta("abc")


@pytest.mark.parametrize("encoded", ["a+b", "a%2Bb"])
def test_delta_plus_token(encoded):
    url = link("skip", "placeholder").replace("placeholder", encoded)
    graph, _ = make(lambda _: httpx.Response(200, json={"value": [], "@odata.nextLink": url}))
    assert graph.mail_folder_delta("abc")["cursor"]["token"] == "a+b"


def test_delta_response_byte_cap():
    graph, _ = make(lambda _: httpx.Response(200, content=b"x" * 12_000_001))
    with pytest.raises(GraphError, match="Graph response too large"):
        graph.mail_folder_delta("abc")


@pytest.mark.parametrize("query", ["a\uff02b", "a\uff3cb"])
def test_search_rejects_nfkc_quote_and_backslash(query):
    graph, _ = make(lambda _: pytest.fail("network"))
    with pytest.raises(GraphError, match="Invalid search parameters"):
        graph.search_messages(query=query)
