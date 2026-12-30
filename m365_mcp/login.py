"""One-time interactive login; never run through a noninteractive log stream."""

import argparse
import getpass
import sys
import warnings

import msal

from .auth import (
    SCOPE,
    AuthConfig,
    AuthError,
    CacheStore,
    TokenRefused,
    make_app,
    validate_response,
)


def login(config: AuthConfig, browser: bool = False) -> None:
    """Perform one interactive login and persist only a verified token response."""
    if not sys.stdin.isatty() or not sys.stdout.isatty() or not sys.stderr.isatty():
        raise AuthError("Interactive terminal required")
    store = CacheStore(config.cache_path)
    with store.locked():
        try:
            store.load()  # Fail closed on an existing unsafe cache.
            cache = msal.SerializableTokenCache()
            app = make_app(config, cache)
            if browser:
                flow = app.initiate_auth_code_flow([SCOPE], redirect_uri="http://localhost")
                url = flow.get("auth_uri")
                if not isinstance(url, str):
                    raise AuthError("Login failed")
                print(url)
                with warnings.catch_warnings():
                    warnings.simplefilter("error", getpass.GetPassWarning)
                    redirect = getpass.getpass("Paste redirect URL: ")
                from urllib.parse import parse_qs, urlsplit

                parsed = urlsplit(redirect)
                if (
                    parsed.scheme != "http"
                    or parsed.netloc != "localhost"
                    or parsed.path not in ("", "/")
                    or parsed.fragment
                ):
                    raise TokenRefused("Login refused")
                params = parse_qs(parsed.query, keep_blank_values=True)
                if any(len(v) != 1 for v in params.values()):
                    raise TokenRefused("Login refused")
                result = app.acquire_token_by_auth_code_flow(
                    flow, {k: v[0] for k, v in params.items()}
                )
            else:
                flow = app.initiate_device_flow(scopes=[SCOPE])
                uri, code = flow.get("verification_uri"), flow.get("user_code")
                if not isinstance(uri, str) or not isinstance(code, str):
                    raise AuthError("Login failed")
                print(f"Open {uri} and enter {code}")
                result = app.acquire_token_by_device_flow(flow)
            scopes = validate_response(result, config)
            accounts = app.get_accounts()
            if (
                len(accounts) != 1
                or str(accounts[0].get("local_account_id", "")).lower() != config.account_id
                or str(accounts[0].get("realm", "")).lower() != config.tenant_id
            ):
                raise TokenRefused("Login refused")
            store.save(cache, scopes)
        except AuthError:
            raise
        except Exception:
            raise AuthError("Login failed") from None


def main() -> int:
    parser = argparse.ArgumentParser(description="Sign in to Microsoft 365")
    parser.add_argument("--browser", action="store_true", help="use a browser authorization code")
    args = parser.parse_args()
    try:
        login(AuthConfig.from_env(), args.browser)
    except AuthError:
        print("Login failed", file=sys.stderr)
        return 1
    print("Login successful")
    return 0


if __name__ == "__main__":
    sys.exit(main())
