import asyncio
import logging
from unittest.mock import Mock

import pytest
from starlette.testclient import TestClient

from m365_mcp import server


@pytest.fixture(autouse=True)
def restore_loggers():
    prefixes = ("mcp", "httpx", "httpcore", "msal", "uvicorn")
    states = {
        name: (logger.disabled, logger.level)
        for name, logger in logging.root.manager.loggerDict.items()
        if isinstance(logger, logging.Logger)
    }
    yield
    for name, logger in logging.root.manager.loggerDict.items():
        if isinstance(logger, logging.Logger) and name.startswith(prefixes):
            logger.disabled, logger.level = states.get(name, (False, logging.NOTSET))


KEY = b"k" * 32
HEADERS = [
    (b"host", b"testserver"),
    (b"content-type", b"application/json"),
    (b"authorization", b"Bearer " + KEY),
]


def scope(path="/mcp", headers=None):
    return {
        "type": "http",
        "asgi": {"version": "3.0"},
        "http_version": "1.1",
        "method": "POST",
        "scheme": "http",
        "path": path,
        "raw_path": path.encode(),
        "query_string": b"",
        "headers": headers or HEADERS,
        "server": ("testserver", 80),
        "client": ("127.0.0.1", 1),
        "root_path": "",
    }


def test_streamed_oversize_never_reaches_graph():
    async def run():
        graph = Mock()
        app = server.create_app(graph, KEY, ["testserver"], [])
        events = iter(
            [
                {"type": "http.request", "body": b"a" * 600_000, "more_body": True},
                {"type": "http.request", "body": b"b" * 600_000, "more_body": False},
            ]
        )
        sent = []

        async def receive():
            return next(events)

        async def send(event):
            sent.append(event)

        await app(scope(), receive, send)
        assert sent[0]["status"] == 413
        assert not graph.method_calls

    asyncio.run(run())


def test_slots_timeout_health_disconnect_and_release(monkeypatch):
    async def run():
        monkeypatch.setattr(server, "BODY_TIMEOUT_SECONDS", 0.1)
        graph = Mock()
        app = server.create_app(graph, KEY, ["testserver"], [])
        gate = asyncio.Event()
        entered = 0

        async def stalled():
            nonlocal entered
            entered += 1
            await gate.wait()
            return {"type": "http.disconnect"}

        async def request(s, receive):
            sent = []

            async def send(event):
                sent.append(event)

            await app(s, receive, send)
            return sent

        tasks = [
            asyncio.create_task(request(scope(), stalled)) for _ in range(server.MAX_IN_FLIGHT)
        ]
        while entered < server.MAX_IN_FLIGHT:
            await asyncio.sleep(0)
        assert (await request(scope(), stalled))[0]["status"] == 503
        bad_auth = [(b"host", b"testserver"), (b"authorization", b"Bearer wrong")]
        assert (await request(scope(headers=bad_auth), stalled))[0]["status"] == 401
        health = scope("/healthz")
        health["method"] = "GET"
        assert (await request(health, stalled))[0]["status"] == 200
        assert all(result[0]["status"] == 408 for result in await asyncio.gather(*tasks))
        gate.set()
        assert await request(scope(), stalled) == []
        assert not graph.method_calls

    asyncio.run(run())


def test_rejected_input_not_logged(caplog):
    graph = Mock()
    app = server.create_app(graph, KEY, ["testserver"], [])
    headers = {
        "authorization": "Bearer " + KEY.decode(),
        "accept": "application/json, text/event-stream",
    }
    markers = [
        "host-sentinel.invalid",
        "https://origin-sentinel.invalid",
        "content-sentinel",
        "argument-sentinel",
    ]
    with caplog.at_level(logging.DEBUG), TestClient(app) as c:
        assert c.post("/mcp", headers=headers | {"host": markers[0]}).status_code == 403
        assert c.post("/mcp", headers=headers | {"origin": markers[1]}).status_code == 403
        c.post("/mcp", headers=headers | {"content-type": markers[2]}, content="{}")
        c.post(
            "/mcp",
            headers=headers,
            json={
                "jsonrpc": "2.0",
                "id": 1,
                "method": "tools/call",
                "params": {
                    "name": "read_message",
                    "arguments": {"message_id": {"bad": markers[3]}},
                },
            },
        )
    assert all(value not in caplog.text for value in markers)
    assert not graph.method_calls
