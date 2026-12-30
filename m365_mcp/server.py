"""Serve only the scaffold's static health endpoint."""

import os
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer


class HealthHandler(BaseHTTPRequestHandler):
    def version_string(self) -> str:
        return "m365-mcp"

    def do_GET(self) -> None:
        if self.path != "/healthz":
            self.send_error(HTTPStatus.NOT_FOUND)
            return

        body = b"OK\n"
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


def main() -> None:
    port = int(os.environ.get("M365_MCP_PORT", "8080"))
    with ThreadingHTTPServer(("0.0.0.0", port), HealthHandler) as server:
        server.serve_forever()


if __name__ == "__main__":
    main()
