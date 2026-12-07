"""Graph client construction with execution-time scoped secrets.

The credential value never leaves this module: it is read from the host's scoped secret
lookup inside the call, handed to the SDK, and never stored, logged or echoed. Every
failure raised here is a sanitized taxonomy error -- raw Azure text (which can quote the
credential) is chained as ``__cause__`` and is not part of the message.
"""
from __future__ import annotations

import hashlib
import json
import os
import stat
import tempfile
import threading
from pathlib import Path

from .contract import Settings, delegated_scopes
from .errors import MESSAGES, SAFE_RETRY_METHODS, GraphError
from .preflight import SECRET_ENV_NAME

GRAPH_DEFAULT_SCOPE = "https://graph.microsoft.com/.default"
DELEGATED_CACHE_NAME = "hermes-microsoft365"


def _graph_sdk_client(settings: Settings, credentials, scopes):
    import httpx
    from msgraph import GraphServiceClient

    from kiota_abstractions.api_error import APIError
    from kiota_authentication_azure.azure_identity_authentication_provider import (
        AzureIdentityAuthenticationProvider,
    )
    from kiota_http.httpx_request_adapter import REQUEST_OPTIONS_KEY
    from kiota_http.middleware.options.redirect_handler_option import RedirectHandlerOption
    from kiota_http.middleware.options.retry_handler_option import RetryHandlerOption
    from msgraph.graph_request_adapter import GraphRequestAdapter, options as graph_options
    from msgraph_core import GraphClientFactory

    retry_key, redirect_key = RetryHandlerOption.get_key(), RedirectHandlerOption.get_key()
    no_retry = RetryHandlerOption(max_retries=0, should_retry=False)
    no_redirect = RedirectHandlerOption(should_redirect=False)
    # Synchronous handlers execute successive SDK requests on separate event
    # loops. A pooled connection from the previous loop is no longer usable.
    http_client = GraphClientFactory.create_with_default_middleware(
        client=httpx.AsyncClient(
            base_url="https://graph.microsoft.com/v1.0",
            limits=httpx.Limits(max_keepalive_connections=0),
        ),
        options={**graph_options, retry_key: no_retry, redirect_key: no_redirect},
    )
    http_client.follow_redirects = False

    class HermesGraphAdapter(GraphRequestAdapter):
        def set_base_url_for_request_information(self, request_info):
            # Generated Graph templates already supply the slash before the resource.
            request_info.path_parameters["baseurl"] = self.base_url.rstrip("/")

        def get_request_from_request_information(self, request_info, parent_span, attribute_span):
            request = super().get_request_from_request_information(
                request_info, parent_span, attribute_span
            )
            request_options = request.extensions[REQUEST_OPTIONS_KEY]
            # Preserve strict per-request options, but never let options opt into replay.
            retry = request_options.get(retry_key)
            if retry is not None and retry.should_retry:
                request_options[retry_key] = no_retry
            redirect = request_options.get(redirect_key)
            if redirect is not None and redirect.should_redirect:
                request_options[redirect_key] = no_redirect
            # msgraph-core 1.5.1 gates its pipeline on this legacy attribute, while
            # Kiota 1.14.2 stores the very same options in httpx extensions.
            request.options = request_options
            return request

        async def retry_cae_response_if_required(self, response, request_info, claims):
            # Kiota's claims challenge runs outside its RetryHandler middleware.
            method = request_info.http_method
            retry = request_info.request_options.get(retry_key)
            if method is None or method.value not in SAFE_RETRY_METHODS or (
                retry is not None and (retry.max_retry == 0 or not retry.should_retry)
            ):
                return response
            return await super().retry_cae_response_if_required(response, request_info, claims)

        async def throw_failed_responses(self, response, error_map, parent_span, attribute_span):
            # Kiota otherwise treats an unfollowed redirect with Location as success.
            if response.is_redirect and response.status_code != 304:
                raise APIError("Graph redirect was not followed", response.status_code, response.headers)
            return await super().throw_failed_responses(response, error_map, parent_span, attribute_span)

    provider = AzureIdentityAuthenticationProvider(credentials, scopes=scopes)
    adapter = HermesGraphAdapter(provider, client=http_client)
    return GraphServiceClient(credentials=credentials, scopes=scopes, request_adapter=adapter)


_DELEGATED_CREDENTIALS: dict[Path, _PersistentDeviceCredential] = {}
_DELEGATED_LOCK = threading.Lock()
_AUTH_RECORD_LIMIT = 16_384


def _load_authentication_record(path: Path, client_id: str):
    from azure.identity import AuthenticationRecord

    if os.name != "posix":
        # Do not read records where owner and POSIX file mode cannot be verified.
        return None
    try:
        # Do not follow links or read an account record accessible to other users.
        fd = os.open(path, os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK)
        with os.fdopen(fd, 'r', encoding='utf-8') as stream:
            info = os.fstat(stream.fileno())
            if not stat.S_ISREG(info.st_mode) or stat.S_IMODE(info.st_mode) != 0o600 or info.st_uid != os.getuid():
                return None
            data = stream.read(_AUTH_RECORD_LIMIT + 1)
        if len(data) <= _AUTH_RECORD_LIMIT:
            record = AuthenticationRecord.deserialize(data)
            if record.client_id.casefold() == client_id.casefold():
                return record
    except (OSError, ValueError, KeyError, TypeError, AttributeError):
        # Missing, unreadable, or obsolete records require a fresh SDK login.
        pass
    return None


def _save_authentication_record(path: Path, record):
    # Account metadata only. Azure Identity owns the encrypted token cache.
    if os.name != "posix":
        return
    path.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8', dir=path.parent, delete=False) as stream:
        temporary = Path(stream.name)
        try:
            os.fchmod(stream.fileno(), 0o600)
            stream.write(record.serialize())
            stream.flush()
            os.replace(temporary, path)
        finally:
            temporary.unlink(missing_ok=True)


class _PersistentDeviceCredential:
    def __init__(self, credential, record_path: Path):
        self._credential = credential
        self._record_path = record_path
        # Different Graph clients can ask for tokens concurrently on different threads.
        self._lock = threading.Lock()

    def get_token(self, *scopes: str, **kwargs):
        from azure.identity import AuthenticationRequiredError

        with self._lock:
            try:
                return self._credential.get_token(*scopes, **kwargs)
            except AuthenticationRequiredError:
                record = self._credential.authenticate(scopes=scopes, **kwargs)
                try:
                    _save_authentication_record(self._record_path, record)
                except OSError:
                    # Persistence is optional when the profile directory isn't writable.
                    pass
                return self._credential.get_token(*scopes, **kwargs)


def _delegated_client(settings: Settings):
    """Build a delegated Graph client using device-code OAuth and OS-protected cache.

    Device-code interaction is intentionally owned by Azure Identity; the plugin never
    handles passwords, refresh tokens, or access tokens. The persistent cache is encrypted
    by the platform broker when available and unencrypted fallback is refused.
    """
    if not settings.tenant_id or not settings.client_id:
        raise _failure("configuration_error")
    # MSAL owns OIDC reserved scopes and rejects them in caller-supplied scopes.
    scopes = tuple(dict.fromkeys(delegated_scopes(settings)))
    if not scopes:
        raise _failure("configuration_error")
    from azure.identity import DeviceCodeCredential, TokenCachePersistenceOptions

    try:
        from hermes_constants import get_hermes_home

        identity = (settings.tenant_id, settings.client_id, sorted(scopes), DELEGATED_CACHE_NAME)
        fingerprint = hashlib.sha256(json.dumps(identity).encode()).hexdigest()
        record_path = get_hermes_home().resolve() / "microsoft365" / f"account-{fingerprint}.json"
        with _DELEGATED_LOCK:
            credential = _DELEGATED_CREDENTIALS.get(record_path)
            if credential is None:
                sdk_credential = DeviceCodeCredential(
                    tenant_id=settings.tenant_id,
                    client_id=settings.client_id,
                    cache_persistence_options=TokenCachePersistenceOptions(
                        name=DELEGATED_CACHE_NAME, allow_unencrypted_storage=False,
                    ),
                    authentication_record=_load_authentication_record(record_path, settings.client_id),
                    disable_automatic_authentication=True,
                )
                credential = _PersistentDeviceCredential(sdk_credential, record_path)
                _DELEGATED_CREDENTIALS[record_path] = credential
        return _graph_sdk_client(settings, credential, list(scopes))
    except GraphError:
        raise
    except Exception as exc:
        raise _failure("authentication_required", exc)


def _failure(category: str, cause: BaseException | None = None) -> GraphError:
    error = GraphError(category, MESSAGES[category])
    if cause is not None:
        error.__cause__ = cause
        error.__suppress_context__ = True
    return error


def create_graph_client(settings: Settings):
    """Build the Graph client for the application auth mode, fail-closed.

    Categories: ``unsupported_auth_mode`` when the configured mode is not implemented,
    ``configuration_error`` when the identity settings are incomplete,
    ``authentication_required`` when no secret is available or the credential cannot be
    constructed.
    """
    if settings.authentication_mode == "delegated":
        return _delegated_client(settings)
    if settings.authentication_mode != "application":
        raise _failure("unsupported_auth_mode")
    if not settings.tenant_id or not settings.client_id:
        raise _failure("configuration_error")

    from agent.secret_scope import get_secret

    secret = get_secret(SECRET_ENV_NAME, None)
    if not secret:
        raise _failure("authentication_required")

    from azure.identity import ClientSecretCredential

    try:
        credential = ClientSecretCredential(
            tenant_id=settings.tenant_id,
            client_id=settings.client_id,
            client_secret=secret,
        )
    except GraphError:
        raise
    except Exception as exc:
        # A raw credential failure may quote the secret; it is chained, never reported.
        raise _failure("authentication_required", exc)

    try:
        return _graph_sdk_client(settings, credential, [GRAPH_DEFAULT_SCOPE])
    except GraphError:
        raise
    except Exception as exc:
        raise _failure("configuration_error", exc)
