"""Private MSAL cache and a silent-only Microsoft Graph token provider."""

import contextlib
import fcntl
import json
import logging
import os
import stat
import tempfile
import threading
import uuid
from dataclasses import dataclass, field
from pathlib import Path

import msal

_PREFIX = "https://graph.microsoft.com/"
SCOPES = [
    _PREFIX + scope
    for scope in (
        "Mail.ReadWrite",
        "Calendars.ReadWrite",
        "Calendars.Read.Shared",
        "Contacts.Read",
        "Contacts.Read.Shared",
        "Tasks.ReadWrite",
    )
]
SCOPE = SCOPES[0]  # Compatibility with the existing interactive login module.
_REQUIRED = {scope[len(_PREFIX) :].lower() for scope in SCOPES}
_ALLOWED = _REQUIRED | {"openid", "profile", "email", "offline_access"}

# MSAL debug and warning messages can contain response data or identifiers.
logging.getLogger("msal").disabled = True
logging.getLogger("msal").setLevel(logging.CRITICAL + 1)


class AuthError(Exception):
    """An authentication operation failed safely."""


class LoginRequired(AuthError):
    """A one-time login is required."""


class TokenRefused(AuthError):
    """An identity, scope, or cache integrity check failed."""


def _guid(value: str) -> str:
    try:
        return str(uuid.UUID(value))
    except (ValueError, TypeError, AttributeError):
        raise AuthError("Invalid authentication configuration") from None


@dataclass(frozen=True, repr=False)
class AuthConfig:
    tenant_id: str = field(repr=False)
    client_id: str = field(repr=False)
    account_id: str = field(repr=False)
    cache_path: Path = field(repr=False)

    def __post_init__(self) -> None:
        for name in ("tenant_id", "client_id", "account_id"):
            object.__setattr__(self, name, _guid(getattr(self, name)))
        object.__setattr__(self, "cache_path", Path(self.cache_path))

    @classmethod
    def from_env(cls) -> "AuthConfig":
        return cls(
            os.environ.get("M365_TENANT_ID", ""),
            os.environ.get("M365_CLIENT_ID", ""),
            os.environ.get("M365_ACCOUNT_ID", ""),
            Path(os.environ.get("M365_TOKEN_CACHE_PATH", "/data/token-cache.json")),
        )


def _scopes(value: object) -> list[str]:
    if not isinstance(value, (str, list)):
        raise TokenRefused("Token refused")
    items = value.split() if isinstance(value, str) else value
    if not items or not all(isinstance(s, str) and s for s in items):
        raise TokenRefused("Token refused")
    result = set()
    for scope in items:
        s = scope.lower()
        if s.startswith(_PREFIX):
            s = s[len(_PREFIX) :]
        result.add(s)
    if not result <= _ALLOWED:
        raise TokenRefused("Token refused")
    return sorted(result)


def _require_scopes(scopes: list[str]) -> None:
    if not _REQUIRED <= set(scopes):
        raise LoginRequired("Sign in again to grant required permissions")


def _identity(claims: object, config: AuthConfig) -> None:
    if not isinstance(claims, dict):
        raise TokenRefused("Token refused")
    try:
        valid = (
            _guid(claims.get("tid")) == config.tenant_id
            and _guid(claims.get("oid")) == config.account_id
        )
    except AuthError:
        valid = False
    if not valid:
        raise TokenRefused("Token refused")


def validate_response(result: object, config: AuthConfig) -> list[str]:
    """Validate an identity-provider response and return canonical scopes."""
    if not isinstance(result, dict) or not isinstance(result.get("access_token"), str):
        raise LoginRequired("Login required")
    _identity(result.get("id_token_claims"), config)
    scopes = _scopes(result.get("scope"))
    _require_scopes(scopes)
    return scopes


def _private(path: Path, directory: bool) -> None:
    st = path.lstat()
    expected_type = stat.S_ISDIR(st.st_mode) if directory else stat.S_ISREG(st.st_mode)
    if not expected_type or stat.S_IMODE(st.st_mode) != (0o700 if directory else 0o600):
        raise TokenRefused("Token cache unavailable")


class CacheStore:
    """Serialize and lock the private token cache across processes."""

    def __init__(self, path: Path):
        self.path = Path(path)

    @contextlib.contextmanager
    def locked(self):
        try:
            self.path.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
            _private(self.path.parent, True)
            lock_path = self.path.with_name(self.path.name + ".lock")
            fd = os.open(lock_path, os.O_CREAT | os.O_RDWR | os.O_NOFOLLOW, 0o600)
            with os.fdopen(fd, "r+") as lock:
                _private(lock_path, False)
                fcntl.flock(lock, fcntl.LOCK_EX)
                try:
                    yield
                finally:
                    fcntl.flock(lock, fcntl.LOCK_UN)
        except AuthError:
            raise
        except Exception:
            raise TokenRefused("Token cache unavailable") from None

    def load(self) -> tuple[msal.SerializableTokenCache, list[str] | None]:
        cache = msal.SerializableTokenCache()
        if not self.path.exists() and not self.path.is_symlink():
            return cache, None
        try:
            _private(self.path, False)
            data = json.loads(self.path.read_text())
            if not isinstance(data, dict) or data.get("version") != 1:
                raise ValueError
            raw_scopes = data.get("scopes")
            # Older versions recorded MSAL's User.Read along with mail-only consent.
            # Accept that legacy metadata only so the user can sign in again.
            if isinstance(raw_scopes, list) and all(isinstance(s, str) for s in raw_scopes):
                normalized = {s.lower().removeprefix(_PREFIX) for s in raw_scopes}
                if "mail.readwrite" in normalized and normalized <= {
                    "mail.readwrite",
                    "user.read",
                    "openid",
                    "profile",
                    "email",
                    "offline_access",
                }:
                    raw_scopes = sorted(normalized - {"user.read"})
            scopes = _scopes(raw_scopes)
            if not isinstance(data.get("cache"), str):
                raise ValueError
            cache.deserialize(data["cache"])
            return cache, scopes
        except Exception:
            raise TokenRefused("Token cache unavailable") from None

    def save(self, cache: msal.SerializableTokenCache, scopes: list[str]) -> None:
        tmp = None
        try:
            scopes = _scopes(scopes)
            payload = json.dumps({"version": 1, "scopes": scopes, "cache": cache.serialize()})
            fd, tmp = tempfile.mkstemp(prefix=".token-", dir=self.path.parent)
            with os.fdopen(fd, "w") as output:
                os.fchmod(output.fileno(), 0o600)
                output.write(payload)
                output.flush()
                os.fsync(output.fileno())
            os.replace(tmp, self.path)
            tmp = None
            directory_fd = os.open(self.path.parent, os.O_RDONLY | os.O_DIRECTORY)
            try:
                os.fsync(directory_fd)
            finally:
                os.close(directory_fd)
        except Exception:
            raise TokenRefused("Token cache unavailable") from None
        finally:
            if tmp is not None:
                with contextlib.suppress(OSError):
                    os.unlink(tmp)


def make_app(config: AuthConfig, cache: msal.SerializableTokenCache):
    return msal.PublicClientApplication(
        config.client_id,
        authority=f"https://login.microsoftonline.com/{config.tenant_id}",
        token_cache=cache,
        enable_pii_log=False,
    )


class TokenProvider:
    """Obtain a verified token silently, reloading the shared cache each time."""

    def __init__(self, config: AuthConfig):
        self._config = config
        self._store = CacheStore(config.cache_path)
        self._lock = threading.Lock()

    def get_token(self) -> str:
        with self._lock, self._store.locked():
            try:
                cache, scopes = self._store.load()
                if scopes is None:
                    raise LoginRequired("Login required")
                _require_scopes(scopes)
                app = make_app(self._config, cache)
                accounts = app.get_accounts()
                matches = [
                    a
                    for a in accounts
                    if isinstance(a, dict)
                    and str(a.get("local_account_id", "")).lower() == self._config.account_id
                    and str(a.get("realm", "")).lower() == self._config.tenant_id
                ]
                if len(matches) != 1 or len(accounts) != 1:
                    raise TokenRefused("Token refused")
                result = app.acquire_token_silent_with_error(SCOPES, account=matches[0])
                if not result or "access_token" not in result:
                    raise LoginRequired("Login required")
                if result.get("token_source") == "cache":
                    _scopes(scopes)
                    entries = [
                        entry
                        for entry in cache.search(cache.CredentialType.ACCESS_TOKEN)
                        if entry.get("secret") == result["access_token"]
                    ]
                    if len(entries) != 1:
                        raise TokenRefused("Token refused")
                    _require_scopes(_scopes(entries[0].get("target")))
                else:
                    scopes = validate_response(result, self._config)
                    self._store.save(cache, scopes)
                token = result["access_token"]
                if not isinstance(token, str) or not token:
                    raise TokenRefused("Token refused")
                return token
            except AuthError:
                raise
            except Exception:
                raise AuthError("Authentication unavailable") from None
