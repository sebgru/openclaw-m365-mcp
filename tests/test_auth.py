import json
import logging
import os
import stat
from pathlib import Path

import msal
import pytest

from m365_mcp import auth, login

TENANT = "11111111-1111-1111-1111-111111111111"
CLIENT = "22222222-2222-2222-2222-222222222222"
ACCOUNT = "33333333-3333-3333-3333-333333333333"
SECRET = "PRIVATE-SECRET-DO-NOT-LOG"


@pytest.fixture
def config(tmp_path):
    directory = tmp_path / "private"
    return auth.AuthConfig(TENANT, CLIENT, ACCOUNT, directory / "cache.json")


def response(**changes):
    result = {
        "access_token": SECRET,
        "scope": " ".join(auth.SCOPES) + " openid",
        "id_token_claims": {"tid": TENANT, "oid": ACCOUNT},
        "token_source": "identity_provider",
    }
    result.update(changes)
    return result


class FakeApp:
    def __init__(self):
        self.result = response()
        self.accounts = [{"local_account_id": ACCOUNT, "realm": TENANT}]
        self.flow = {"verification_uri": "https://example.invalid", "user_code": SECRET}

    def get_accounts(self):
        return self.accounts

    def populate(self):
        self.cache.deserialize(
            json.dumps(
                {
                    "AccessToken": {
                        "test": {
                            "secret": SECRET,
                            "target": " ".join(auth.SCOPES),
                            "credential_type": "AccessToken",
                            "expires_on": "4102444800",
                        }
                    }
                }
            )
        )

    def acquire_token_silent_with_error(self, scopes, account):
        assert scopes == auth.SCOPES
        if self.result.get("token_source") != "cache":
            self.populate()
        return self.result

    def initiate_device_flow(self, scopes):
        assert scopes == auth.SCOPES
        return self.flow

    def acquire_token_by_device_flow(self, flow):
        self.populate()
        return self.result

    def initiate_auth_code_flow(self, scopes, redirect_uri):
        assert scopes == auth.SCOPES
        assert redirect_uri == "http://localhost"
        return {"auth_uri": "https://example.invalid", "state": "state"}

    def acquire_token_by_auth_code_flow(self, flow, params):
        assert params["state"] == "state"
        return self.result


@pytest.fixture
def fake(monkeypatch):
    app = FakeApp()

    def make_app(config, cache):
        app.cache = cache
        return app

    monkeypatch.setattr(auth, "make_app", make_app)
    monkeypatch.setattr(login, "make_app", make_app)
    return app


def seed(config):
    store = auth.CacheStore(config.cache_path)
    with store.locked():
        cache = msal.SerializableTokenCache()
        cache.deserialize(
            json.dumps(
                {
                    "AccessToken": {
                        "test": {
                            "secret": SECRET,
                            "target": " ".join(auth.SCOPES),
                            "credential_type": "AccessToken",
                            "expires_on": "4102444800",
                        }
                    }
                }
            )
        )
        store.save(cache, auth.SCOPES)


@pytest.mark.parametrize("field", ["tenant_id", "client_id", "account_id"])
def test_invalid_config(field, config):
    values = dict(
        tenant_id=TENANT, client_id=CLIENT, account_id=ACCOUNT, cache_path=config.cache_path
    )
    values[field] = SECRET
    with pytest.raises(auth.AuthError) as exc:
        auth.AuthConfig(**values)
    assert SECRET not in str(exc.value)


def test_from_env(monkeypatch, config):
    for key, value in (
        ("M365_TENANT_ID", TENANT),
        ("M365_CLIENT_ID", CLIENT),
        ("M365_ACCOUNT_ID", ACCOUNT),
        ("M365_TOKEN_CACHE_PATH", str(config.cache_path)),
    ):
        monkeypatch.setenv(key, value)
    assert auth.AuthConfig.from_env() == config
    assert TENANT not in repr(config)


@pytest.mark.parametrize(
    "changes",
    [
        {"scope": None},
        {"scope": "Mail.ReadWrite Mail.Send"},
        {"scope": "Mail.ReadWrite https://other.example/User.Read"},
        {"id_token_claims": None},
        {"id_token_claims": {"tid": TENANT, "oid": CLIENT}},
        {"id_token_claims": {"tid": CLIENT, "oid": ACCOUNT}},
        {"id_token_claims": {"tid": SECRET, "oid": ACCOUNT}},
    ],
)
def test_refused_response_never_persisted_or_reused(config, fake, changes, caplog):
    seed(config)
    before = config.cache_path.read_bytes()
    fake.result = response(**changes)
    provider = auth.TokenProvider(config)
    with caplog.at_level(logging.DEBUG):
        for _ in range(2):
            with pytest.raises(auth.TokenRefused) as exc:
                provider.get_token()
            assert SECRET not in str(exc.value)
    assert config.cache_path.read_bytes() == before
    assert SECRET not in caplog.text


def test_cache_hit_and_refreshed_response(config, fake):
    seed(config)
    provider = auth.TokenProvider(config)
    assert provider.get_token() == SECRET
    fake.result = {"access_token": SECRET, "token_source": "cache"}
    assert provider.get_token() == SECRET
    assert stat.S_IMODE(config.cache_path.stat().st_mode) == 0o600
    assert stat.S_IMODE(config.cache_path.parent.stat().st_mode) == 0o700
    assert stat.S_IMODE(Path(str(config.cache_path) + ".lock").stat().st_mode) == 0o600


def test_login_during_running_service(config, fake, monkeypatch, capsys):
    monkeypatch.setattr("sys.stdin.isatty", lambda: True)
    monkeypatch.setattr("sys.stdout.isatty", lambda: True)
    monkeypatch.setattr("sys.stderr.isatty", lambda: True)
    provider = auth.TokenProvider(config)
    with pytest.raises(auth.LoginRequired):
        provider.get_token()
    login.login(config)
    assert SECRET in capsys.readouterr().out  # Device code is terminal-only.
    fake.result = {"access_token": SECRET, "token_source": "cache"}
    assert provider.get_token() == SECRET


@pytest.mark.parametrize(
    "data",
    [
        "bad json",
        json.dumps({"version": 1, "cache": "{}"}),
        json.dumps({"version": 1, "cache": "{}", "scopes": ["Mail.Send"]}),
    ],
)
def test_bad_cache_fails_closed(config, fake, data):
    seed(config)
    config.cache_path.write_text(data)
    with pytest.raises(auth.TokenRefused):
        auth.TokenProvider(config).get_token()


@pytest.mark.parametrize("target", ["file", "directory", "lock"])
def test_bad_permissions(config, fake, target):
    seed(config)
    path = {
        "file": config.cache_path,
        "directory": config.cache_path.parent,
        "lock": Path(str(config.cache_path) + ".lock"),
    }[target]
    path.chmod(0o777)
    with pytest.raises(auth.TokenRefused):
        auth.TokenProvider(config).get_token()


def test_atomic_failure_keeps_old_cache(config, monkeypatch):
    seed(config)
    before = config.cache_path.read_bytes()

    def fail(*args):
        raise OSError(SECRET)

    monkeypatch.setattr(os, "replace", fail)
    with pytest.raises(auth.TokenRefused) as exc:
        seed(config)
    assert SECRET not in str(exc.value)
    assert config.cache_path.read_bytes() == before
    assert not list(config.cache_path.parent.glob(".token-*"))


def test_account_and_login_errors(config, fake):
    seed(config)
    fake.accounts = [{"local_account_id": CLIENT, "realm": TENANT}]
    with pytest.raises(auth.TokenRefused):
        auth.TokenProvider(config).get_token()
    fake.accounts = [{"local_account_id": ACCOUNT, "realm": TENANT}]
    fake.result = {"error": SECRET}
    with pytest.raises(auth.LoginRequired) as exc:
        auth.TokenProvider(config).get_token()
    assert SECRET not in str(exc.value)


def test_login_requires_tty(config, monkeypatch):
    monkeypatch.setattr("sys.stdin.isatty", lambda: False)
    with pytest.raises(auth.AuthError):
        login.login(config)


def test_browser_and_refusal(config, fake, monkeypatch):
    for stream in ("stdin", "stdout", "stderr"):
        monkeypatch.setattr(f"sys.{stream}.isatty", lambda: True)
    monkeypatch.setattr(login.getpass, "getpass", lambda _: "http://localhost/?code=x&state=state")
    login.login(config, browser=True)
    before = config.cache_path.read_bytes()
    fake.result = response(scope="Mail.ReadWrite Mail.Send")
    with pytest.raises(auth.TokenRefused):
        login.login(config, browser=True)
    assert config.cache_path.read_bytes() == before
    monkeypatch.setattr(login.getpass, "getpass", lambda _: "https://evil.invalid/?code=x")
    with pytest.raises(auth.TokenRefused):
        login.login(config, browser=True)


def test_exception_and_logging_are_safe(config, fake, monkeypatch, caplog):
    seed(config)

    def fail(*args, **kwargs):
        raise RuntimeError(SECRET)

    monkeypatch.setattr(fake, "acquire_token_silent_with_error", fail)
    with caplog.at_level(logging.DEBUG), pytest.raises(auth.AuthError) as exc:
        auth.TokenProvider(config).get_token()
    assert SECRET not in str(exc.value)
    assert SECRET not in caplog.text
    assert exc.value.__suppress_context__


def test_refused_device_login_does_not_save(config, fake, monkeypatch, capsys):
    for stream in ("stdin", "stdout", "stderr"):
        monkeypatch.setattr(f"sys.{stream}.isatty", lambda: True)
    fake.result = response(scope="Mail.ReadWrite Mail.Send")
    with pytest.raises(auth.TokenRefused):
        login.login(config)
    assert not config.cache_path.exists()
    capsys.readouterr()


def test_empty_or_wrong_account_and_token(config, fake):
    seed(config)
    fake.accounts = []
    with pytest.raises(auth.TokenRefused):
        auth.TokenProvider(config).get_token()
    fake.accounts = [{"local_account_id": ACCOUNT, "realm": CLIENT}]
    with pytest.raises(auth.TokenRefused):
        auth.TokenProvider(config).get_token()
    fake.accounts = [{"local_account_id": ACCOUNT, "realm": TENANT}]
    fake.result = {"access_token": "", "token_source": "cache"}
    with pytest.raises(auth.TokenRefused):
        auth.TokenProvider(config).get_token()


def test_real_cache_rejects_unexpected_effective_scopes(config, fake):
    seed(config)
    store = auth.CacheStore(config.cache_path)
    with store.locked():
        cache, scopes = store.load()
        entries = json.loads(cache.serialize())
        entries["AccessToken"]["test"]["target"] = "Mail.ReadWrite Mail.Send"
        cache.deserialize(json.dumps(entries))
        store.save(cache, scopes)
    fake.result = {"access_token": SECRET, "token_source": "cache"}
    with pytest.raises(auth.TokenRefused):
        auth.TokenProvider(config).get_token()
    fake.result = response(scope="Mail.ReadWrite Mail.Send")
    with pytest.raises(auth.TokenRefused):
        auth.TokenProvider(config).get_token()


def test_refresh_and_login_serialize_cache(config, monkeypatch, capsys):
    import concurrent.futures
    import threading

    seed(config)
    entered = threading.Event()
    release = threading.Event()
    login_started = threading.Event()

    class Identity(FakeApp):
        def __init__(self, cache):
            super().__init__()
            self.cache = cache

        def acquire_token_silent_with_error(self, scopes, account):
            entered.set()
            assert release.wait(5)
            self.populate()
            return response()

        def acquire_token_by_device_flow(self, flow):
            self.populate()
            data = json.loads(self.cache.serialize())
            data["AccessToken"]["test"]["login_marker"] = "login-complete"
            self.cache.deserialize(json.dumps(data))
            return response()

    monkeypatch.setattr(auth, "make_app", lambda config, cache: Identity(cache))
    monkeypatch.setattr(login, "make_app", lambda config, cache: Identity(cache))
    for stream in ("stdin", "stdout", "stderr"):
        monkeypatch.setattr(f"sys.{stream}.isatty", lambda: True)

    def do_login():
        login_started.set()
        login.login(config)

    with concurrent.futures.ThreadPoolExecutor(max_workers=2) as pool:
        refresh = pool.submit(auth.TokenProvider(config).get_token)
        assert entered.wait(5)
        logged_in = pool.submit(do_login)
        assert login_started.wait(5)
        release.set()
        assert refresh.result(timeout=5) == SECRET
        logged_in.result(timeout=5)
    capsys.readouterr()
    with auth.CacheStore(config.cache_path).locked():
        cache, _ = auth.CacheStore(config.cache_path).load()
        assert (
            json.loads(cache.serialize())["AccessToken"]["test"]["login_marker"] == "login-complete"
        )


def test_expanded_scope_allowlist_is_exact():
    assert {s.removeprefix("https://graph.microsoft.com/") for s in auth.SCOPES} == {
        "Mail.ReadWrite",
        "Calendars.ReadWrite",
        "Calendars.Read.Shared",
        "Contacts.Read",
        "Contacts.Read.Shared",
        "Tasks.ReadWrite",
    }
    with pytest.raises(auth.TokenRefused):
        auth._scopes(auth.SCOPES + ["Mail.Send"])
    assert "user.read" in auth._scopes(auth.SCOPES + ["User.Read"])


def test_old_mail_only_cache_requires_sign_in_again(config, fake):
    seed(config)
    data = json.loads(config.cache_path.read_text())
    data["scopes"] = ["mail.readwrite", "user.read", "openid"]
    config.cache_path.write_text(json.dumps(data))
    with pytest.raises(auth.LoginRequired, match="Sign in again"):
        auth.TokenProvider(config).get_token()


def test_cached_token_missing_scope_requires_sign_in_again(config, fake):
    seed(config)
    store = auth.CacheStore(config.cache_path)
    with store.locked():
        cache, scopes = store.load()
        entries = json.loads(cache.serialize())
        entries["AccessToken"]["test"]["target"] = "Mail.ReadWrite"
        cache.deserialize(json.dumps(entries))
        store.save(cache, scopes)
    fake.result = {"access_token": SECRET, "token_source": "cache"}
    with pytest.raises(auth.LoginRequired, match="Sign in again"):
        auth.TokenProvider(config).get_token()


def test_response_missing_scope_requires_sign_in_again(config):
    with pytest.raises(auth.LoginRequired, match="Sign in again"):
        auth.validate_response(response(scope="Mail.ReadWrite"), config)


def test_interactive_login_replaces_old_mail_only_cache(config, fake, monkeypatch):
    seed(config)
    data = json.loads(config.cache_path.read_text())
    data["scopes"] = ["mail.readwrite", "user.read", "openid"]
    config.cache_path.write_text(json.dumps(data))
    for stream in ("stdin", "stdout", "stderr"):
        monkeypatch.setattr(f"sys.{stream}.isatty", lambda: True)
    login.login(config)
    with auth.CacheStore(config.cache_path).locked():
        _, scopes = auth.CacheStore(config.cache_path).load()
    assert set(auth._REQUIRED) <= set(scopes)


READ_ONLY_EXTRAS = [
    "User.Read",
    "Calendars.Read",
    "Mail.Read",
    "Mail.Read.Shared",
    "MailboxFolder.Read",
    "MailboxItem.Read",
    "MailboxSettings.Read",
    "Tasks.Read.Shared",
]


def test_reused_app_with_read_only_extras_is_accepted(config):
    scope = " ".join(auth.SCOPES + READ_ONLY_EXTRAS + ["openid", "profile", "email"])
    scopes = auth.validate_response(response(scope=scope), config)
    assert "mailboxsettings.read" in scopes
    assert not {f"https://graph.microsoft.com/{s}" for s in READ_ONLY_EXTRAS} & set(auth.SCOPES)


@pytest.mark.parametrize(
    "extra",
    [
        "Mail.Send",
        "Mail.Send.Shared",
        "Mail.ReadWrite.Shared",
        "Calendars.ReadWrite.Shared",
        "Contacts.ReadWrite",
        "MailboxSettings.ReadWrite",
        "Tasks.ReadWrite.Shared",
        "Files.Read",
    ],
)
def test_reused_app_with_other_extras_is_refused(config, extra):
    scope = " ".join(auth.SCOPES + READ_ONLY_EXTRAS + [extra])
    with pytest.raises(auth.TokenRefused):
        auth.validate_response(response(scope=scope), config)
