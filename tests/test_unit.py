import json
import logging
from unittest.mock import patch

import httpx
import pytest
from starlette.testclient import TestClient

from m365_mcp.auth import LoginRequired, TokenRefused
from m365_mcp.graph import GraphClient
from m365_mcp.server import _configure_logging, _key, create_app, main

KEY = b"k" * 32
HEADERS = {
    "authorization": "Bearer " + KEY.decode(),
    "accept": "application/json, text/event-stream",
}


class Token:
    def get_token(self):
        return "token-canary"


def client(handler, token=None):
    graph = GraphClient(token or Token(), transport=httpx.MockTransport(handler))
    return TestClient(create_app(graph, KEY, ["testserver"], []))


def rpc(c, method, params=None):
    return c.post(
        "/mcp",
        headers=HEADERS,
        json={"jsonrpc": "2.0", "id": 1, "method": method, "params": params or {}},
    )


def call(c, name, args):
    return rpc(c, "tools/call", {"name": name, "arguments": args}).json()["result"]


def test_tools_and_untrusted():
    def handler(request):
        return httpx.Response(200, json={"value": [{"subject": "canary-subject"}]})

    with client(handler) as c:
        names = {t["name"] for t in rpc(c, "tools/list").json()["result"]["tools"]}
        assert names == {
            "add_task",
            "calendar_events",
            "complete_task",
            "create_draft",
            "create_event",
            "create_reply_draft",
            "list_contacts",
            "list_mail_folders",
            "mail_folder_delta",
            "list_task_lists",
            "list_tasks",
            "read_message",
            "search_messages",
        }
        data = call(c, "search_messages", {})
        assert (
            json.loads(data["content"][0]["text"])["untrusted_mail_data"]["messages"][0]["subject"]
            == "canary-subject"
        )
        assert c.get("/healthz").content == b"OK\n"
        assert c.get("/missing").status_code == 404
        assert c.post("/healthz").status_code == 404


@pytest.mark.parametrize("method", ["GET", "POST", "DELETE", "PUT", "OPTIONS"])
def test_security_every_method(method):
    with client(lambda _: httpx.Response(500)) as c:
        assert c.request(method, "/mcp").status_code == 401
        assert (
            c.request(method, "/mcp", headers={"authorization": "Bearer wrong"}).status_code == 401
        )
        assert (
            c.request(
                method, "/mcp", headers=HEADERS | {"origin": "https://evil.example"}
            ).status_code
            == 403
        )
        assert (
            c.request(method, "/mcp", headers=HEADERS | {"host": "evil.example"}).status_code == 403
        )


@pytest.mark.parametrize("error", [LoginRequired, TokenRefused])
def test_login(error):
    class BadToken:
        def get_token(self):
            raise error("sensitive-canary")

    with client(lambda _: httpx.Response(500), BadToken()) as c:
        result = call(c, "search_messages", {})
        assert result["isError"]
        assert "login required" in json.dumps(result)
        assert "sensitive-canary" not in json.dumps(result)


def test_unknown_draft_and_logs(caplog):
    calls = []

    def handler(request):
        calls.append(request)
        return httpx.Response(503, text="body-canary")

    caplog.set_level(logging.DEBUG)
    with client(handler) as c:
        result = call(
            c,
            "create_draft",
            {"to": ["canary@example.com"], "subject": "subject-canary", "body": "body-canary"},
        )
        assert result["isError"]
        assert "check Drafts" in json.dumps(result)
    assert len(calls) == 1
    for secret in (
        "token-canary",
        "body-canary",
        "subject-canary",
        "canary@example.com",
        KEY.decode(),
    ):
        assert secret not in caplog.text


def test_key_validation(tmp_path, monkeypatch):
    path = tmp_path / "key"
    monkeypatch.setenv("M365_MCP_BEARER_FILE", str(path))
    with pytest.raises(SystemExit):
        _key()
    path.write_text("short")
    with pytest.raises(SystemExit):
        _key()
    path.write_bytes(KEY + b"\n")
    assert _key() == KEY


def test_sensitive_logs_success_and_validation(caplog):
    caplog.set_level(logging.DEBUG)

    def handler(request):
        return httpx.Response(200, json={"value": [{"subject": "subject-private"}]})

    with client(handler) as c:
        result = call(c, "search_messages", {"query": "queryprivate"})
        assert not result["isError"]
        result = call(c, "search_messages", {"top": "invalid-canary"})
        assert result["isError"]
        c.post(
            "/mcp", headers=HEADERS | {"content-type": "canary-content-type"}, content="canary-body"
        )
    assert "tool=search_messages status=ok" in caplog.text
    for secret in (
        "queryprivate",
        "subject-private",
        "token-canary",
        "invalid-canary",
        "canary-content-type",
        "canary-body",
    ):
        assert secret not in caplog.text


def test_exact_allowed_origin():
    graph = GraphClient(Token(), transport=httpx.MockTransport(lambda _: httpx.Response(500)))
    with TestClient(create_app(graph, KEY, ["testserver"], ["https://client.example"])) as c:
        response = c.post(
            "/mcp",
            headers=HEADERS | {"origin": "https://client.example"},
            json={"jsonrpc": "2.0", "id": 1, "method": "tools/list"},
        )
        assert response.status_code == 200
        assert (
            c.get("/mcp", headers=HEADERS | {"origin": "https://client.example.evil"}).status_code
            == 403
        )


def test_real_http_round_trip():
    import socket
    import threading
    import time

    import uvicorn

    graph = GraphClient(
        Token(), transport=httpx.MockTransport(lambda _: httpx.Response(200, json={"value": []}))
    )
    app = create_app(graph, KEY, ["127.0.0.1:*"], [])
    sock = socket.socket()
    sock.bind(("127.0.0.1", 0))
    sock.listen(128)
    port = sock.getsockname()[1]
    server = uvicorn.Server(uvicorn.Config(app, log_config=None, access_log=False))
    thread = threading.Thread(target=server.run, kwargs={"sockets": [sock]})
    thread.start()
    try:
        deadline = time.monotonic() + 5
        while not server.started and thread.is_alive() and time.monotonic() < deadline:
            time.sleep(0.01)
        assert server.started
        with httpx.Client(base_url=f"http://127.0.0.1:{port}", trust_env=False) as c:
            assert c.get("/healthz").content == b"OK\n"
            assert c.post("/mcp").status_code == 401
            assert len(rpc(c, "tools/list").json()["result"]["tools"]) == 13
            result = call(c, "search_messages", {})
            assert json.loads(result["content"][0]["text"])["untrusted_mail_data"]["messages"] == []
    finally:
        server.should_exit = True
        thread.join(timeout=5)
        sock.close()
        assert not thread.is_alive()


def test_only_service_records_reach_container_logs(capsys):
    root = logging.getLogger()
    handlers, level = root.handlers[:], root.level
    # Keep pytest's handlers open while force=True replaces them.
    root.handlers.clear()
    try:
        # The SDK installs its own root handler while the app is built.
        create_app(GraphClient(Token()), KEY, ["testserver"], [])
        _configure_logging()
        logging.getLogger("asyncio").error("traceback-canary")
        logging.getLogger("other").error("other-canary")
        logging.getLogger("m365_mcp.tools").info("tool=x status=ok")
    finally:
        root.handlers[:] = handlers
        root.setLevel(level)
    err = capsys.readouterr().err
    assert "tool=x status=ok" in err
    assert "canary" not in err


def test_safe_graph_error_reaches_caller():
    with client(lambda _: httpx.Response(500)) as c:
        result = call(c, "read_message", {"message_id": "../canary-id"})
    assert result["isError"]
    assert "Invalid message ID." in json.dumps(result)
    assert "canary-id" not in json.dumps(result)


def test_main_runs_without_account_configuration(tmp_path, monkeypatch):
    path = tmp_path / "key"
    path.write_bytes(KEY)
    monkeypatch.setenv("M365_MCP_BEARER_FILE", str(path))
    monkeypatch.setenv("M365_MCP_PORT", "8091")
    for name in ("M365_TENANT_ID", "M365_CLIENT_ID", "M365_ACCOUNT_ID"):
        monkeypatch.delenv(name, raising=False)
    monkeypatch.setenv("M365_MCP_ALLOWED_HOSTS", "testserver")
    with patch("m365_mcp.server._configure_logging"), patch("m365_mcp.server.uvicorn.run") as run:
        main()
    assert run.call_args.kwargs["port"] == 8091
    with TestClient(run.call_args.args[0]) as c:
        assert c.get("/healthz").status_code == 200
        assert "login required" in json.dumps(call(c, "search_messages", {}))
