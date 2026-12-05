"""Graph client construction with execution-time scoped secrets.

The credential value never leaves this module: it is read from the host's scoped secret
lookup inside the call, handed to the SDK, and never stored, logged or echoed. Every
failure raised here is a sanitized taxonomy error -- raw Azure text (which can quote the
credential) is chained as ``__cause__`` and is not part of the message.
"""
from __future__ import annotations

from .contract import SHAREPOINT_WRITE_ACTIONS, Settings, delegated_scopes
from .errors import MESSAGES, GraphError
from .preflight import SECRET_ENV_NAME

GRAPH_DEFAULT_SCOPE = "https://graph.microsoft.com/.default"
DELEGATED_CACHE_NAME = "hermes-microsoft365"


def _graph_sdk_client(settings: Settings, credentials, scopes):
    from msgraph import GraphServiceClient

    if not settings.selected("sharepoint").intersection(SHAREPOINT_WRITE_ACTIONS):
        return GraphServiceClient(credentials=credentials, scopes=scopes)

    from kiota_authentication_azure.azure_identity_authentication_provider import (
        AzureIdentityAuthenticationProvider,
    )
    from kiota_http.middleware.options.retry_handler_option import RetryHandlerOption
    from msgraph.graph_request_adapter import GraphRequestAdapter

    class SingleRequestGraphAdapter(GraphRequestAdapter):
        @staticmethod
        def _exact_request(request_info):
            option = request_info.request_options.get(RetryHandlerOption.get_key())
            return option is not None and option.max_retry == 0

        def set_base_url_for_request_information(self, request_info):
            super().set_base_url_for_request_information(request_info)
            if self._exact_request(request_info):
                # Generated Graph templates already supply the slash before the resource.
                request_info.path_parameters["baseurl"] = self.base_url.rstrip("/")

        async def retry_cae_response_if_required(self, response, request_info, claims):
            # Kiota's claims challenge runs outside its RetryHandler middleware.
            if self._exact_request(request_info):
                return response
            return await super().retry_cae_response_if_required(response, request_info, claims)

    provider = AzureIdentityAuthenticationProvider(credentials, scopes=scopes)
    return GraphServiceClient(request_adapter=SingleRequestGraphAdapter(provider))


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
        cache = TokenCachePersistenceOptions(
            name=DELEGATED_CACHE_NAME,
            allow_unencrypted_storage=False,
        )
        credential = DeviceCodeCredential(
            tenant_id=settings.tenant_id,
            client_id=settings.client_id,
            cache_persistence_options=cache,
        )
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
