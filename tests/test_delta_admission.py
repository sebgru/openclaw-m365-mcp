import asyncio
import json

import pytest
from mcp.server.fastmcp import FastMCP
from test_admission import restore_loggers  # noqa: F401
from test_unit import KEY

from m365_mcp.server import create_app

DELTA = {
    "jsonrpc": "2.0",
    "id": 1,
    "method": "tools/call",
    "params": {"name": "mail_folder_delta", "arguments": {"folder_id": "x"}},
}
OTHER = {
    "jsonrpc": "2.0",
    "id": 2,
    "method": "tools/call",
    "params": {"name": "search_messages", "arguments": {}},
}


def test_delta_admission_and_release(monkeypatch):
    async def run():
        entered = asyncio.Event()
        unblock = asyncio.Event()
        inner_calls = []

        async def inner(scope, receive, send):
            body = (await receive())["body"]
            inner_calls.append(body)
            if body == b"error":
                raise RuntimeError("error")
            if body == b"disconnect":
                raise ConnectionError("disconnect")
            await send({"type": "http.response.start", "status": 200, "headers": []})
            await send({"type": "http.response.body", "body": b"ok"})

        monkeypatch.setattr(FastMCP, "streamable_http_app", lambda self: inner)
        app = create_app(object(), KEY, ["testserver"], [])
        scope = {
            "type": "http",
            "method": "POST",
            "path": "/mcp",
            "headers": [
                (b"host", b"testserver"),
                (b"content-type", b"application/json"),
                (b"authorization", b"Bearer " + KEY),
            ],
            "query_string": b"",
            "scheme": "http",
            "server": ("testserver", 80),
        }

        async def request(body, hold=False, failure=None):
            if not isinstance(body, bytes):
                body = json.dumps(body).encode()
            messages = []

            async def receive():
                return {"type": "http.request", "body": body, "more_body": False}

            async def send(message):
                messages.append(message)
                if message["type"] == "http.response.body":
                    if hold:
                        entered.set()
                        await unblock.wait()
                    if failure:
                        raise failure

            await app(scope, receive, send)
            return messages[0]["status"]

        first = asyncio.create_task(request(DELTA, hold=True))
        await entered.wait()
        assert await request(DELTA) == 503
        assert await request(OTHER) == 200
        assert await request([DELTA, DELTA]) == 503
        # json.loads uses the last duplicate key and interprets escapes.
        escaped = (
            b'{"method":"wrong","method":"tools/call","params":{"name":"mail_folder_\\u0064elta"}}'
        )
        assert await request(escaped) == 503
        unblock.set()
        assert await first == 200
        assert await request(DELTA) == 200
        for failure in (RuntimeError("error"), ConnectionError("disconnect")):
            with pytest.raises(type(failure)):
                await request(DELTA, failure=failure)
            assert await request(DELTA) == 200
        assert await request(b"{invalid") == 200
        assert b"{invalid" in inner_calls

    asyncio.run(run())


def test_other_tool_runs_during_real_delta():
    from concurrent.futures import ThreadPoolExecutor
    from threading import Event

    import httpx
    from test_unit import client, rpc

    entered, release = Event(), Event()

    def handler(request):
        if request.url.path.endswith("/delta"):
            entered.set()
            assert release.wait(5)
            return httpx.Response(
                200,
                json={
                    "value": [],
                    "@odata.deltaLink": "https://graph.microsoft.com/v1.0/me/mailFolders/x/messages/delta?$deltatoken=x",
                },
            )
        return httpx.Response(200, json={"value": []})

    with client(handler) as c, ThreadPoolExecutor() as pool:
        future = pool.submit(rpc, c, "tools/call", DELTA["params"])
        try:
            assert entered.wait(5)
            assert rpc(c, "tools/call", DELTA["params"]).status_code == 503
            response = rpc(c, "tools/call", OTHER["params"])
            assert response.status_code == 200 and not response.json()["result"].get("isError")
        finally:
            release.set()
        assert future.result(timeout=5).status_code == 200


def test_two_delta_calls_in_batch_refused():
    import httpx
    from test_unit import HEADERS, client

    with client(lambda _: httpx.Response(200, json={"value": []})) as c:
        response = c.post("/mcp", headers=HEADERS, json=[DELTA, DELTA])
        assert response.status_code == 503
        assert response.text == "Service unavailable"
