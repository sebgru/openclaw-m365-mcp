from http import HTTPStatus
from http.client import HTTPConnection
from http.server import ThreadingHTTPServer
from threading import Thread
from unittest.mock import patch

import pytest

from m365_mcp.server import HealthHandler, main


@pytest.fixture
def http():
    with ThreadingHTTPServer(("127.0.0.1", 0), HealthHandler) as server:
        thread = Thread(target=server.serve_forever, kwargs={"poll_interval": 0.01})
        thread.start()
        connection = HTTPConnection("127.0.0.1", server.server_port, timeout=2)
        try:
            yield connection
        finally:
            connection.close()
            server.shutdown()
            thread.join()


def test_healthz_is_static_and_unauthenticated(http):
    http.request("GET", "/healthz")
    response = http.getresponse()

    assert response.status == HTTPStatus.OK
    assert response.getheader("Content-Type") == "text/plain; charset=utf-8"
    assert response.getheader("Content-Length") == "3"
    assert response.getheader("Server") == "m365-mcp"
    assert response.read() == b"OK\n"


@pytest.mark.parametrize("path", ["/", "/mcp", "/healthz/", "/healthz?detail=true"])
def test_other_paths_are_not_served(http, path):
    http.request("GET", path)
    assert http.getresponse().status == HTTPStatus.NOT_FOUND


def test_post_cannot_use_health_endpoint(http):
    http.request("POST", "/healthz")
    assert http.getresponse().status == HTTPStatus.NOT_IMPLEMENTED


@pytest.mark.parametrize(("port", "expected"), [(None, 8080), ("8091", 8091)])
def test_main_starts_server_on_expected_port(monkeypatch, port, expected):
    if port is None:
        monkeypatch.delenv("M365_MCP_PORT", raising=False)
    else:
        monkeypatch.setenv("M365_MCP_PORT", port)

    with patch("m365_mcp.server.ThreadingHTTPServer") as server:
        main()

    server.assert_called_once_with(("0.0.0.0", expected), HealthHandler)
    server.return_value.__enter__.return_value.serve_forever.assert_called_once_with()
