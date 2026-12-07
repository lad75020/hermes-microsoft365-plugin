"""Sanitized FastAPI surface for the Microsoft 365 native dashboard.

This module deliberately keeps configuration persistence and the capability catalogue behind
small functions so it can be imported in a Hermes-free test environment.
"""
from __future__ import annotations

from copy import deepcopy
from dataclasses import asdict
from importlib import import_module
from importlib.machinery import ModuleSpec
from importlib.util import module_from_spec
import json
from pathlib import Path
import sys
from typing import Any

try:
    from fastapi import APIRouter, FastAPI, Request
    from fastapi.responses import JSONResponse
    from starlette.concurrency import run_in_threadpool
except ImportError:  # pragma: no cover - the host supplies FastAPI
    APIRouter = None  # type: ignore[assignment]
    FastAPI = None  # type: ignore[assignment]
    Request = Any  # type: ignore[misc,assignment]
    JSONResponse = None  # type: ignore[assignment]

# Hermes loads this entry by file path without putting the installed package on
# sys.path. Resolve sibling modules in a private package rooted at this install.
if __package__:
    _package = __package__.rsplit(".", 1)[0]
else:
    _package = f"{__name__}_local"
    _spec = ModuleSpec(_package, loader=None, is_package=True)
    _spec.submodule_search_locations = [str(Path(__file__).resolve().parents[1])]
    sys.modules.setdefault(_package, module_from_spec(_spec))

_contract = import_module(f"{_package}.contract")
_preflight = import_module(f"{_package}.preflight")
ConfigurationError = _contract.ConfigurationError
OPERATION_REGISTRY = _contract.OPERATION_REGISTRY
Settings = _contract.Settings
operation_status = _contract.operation_status
build_preflight = _preflight.build_preflight
operation_permissions = _preflight.operation_permissions

try:  # Hermes is optional when this package is tested outside the host.
    from hermes_cli.config import load_config, save_config
except ImportError:  # pragma: no cover - exercised only without Hermes installed
    _LOCAL_CONFIG: dict[str, Any] = {}

    def load_config() -> dict[str, Any]:
        return deepcopy(_LOCAL_CONFIG)

    def save_config(config: dict[str, Any], **_: Any) -> None:
        _LOCAL_CONFIG.clear()
        _LOCAL_CONFIG.update(deepcopy(config))


_ALLOWED_FIELDS = frozenset({"tenant_id", "client_id", "user_id", "authentication_mode", "capabilities"})
_PLUGIN_PATH = ("plugins", "entries", "microsoft365", "settings")


def _settings_from_config() -> tuple[Settings | None, list[str]]:
    try:
        config = load_config() or {}
        current: Any = config
        for key in _PLUGIN_PATH:
            if not isinstance(current, dict):
                current = {}
                break
            current = current.get(key, {})
        if not isinstance(current, dict):
            return None, ["invalid Microsoft 365 configuration"]
        return Settings.from_mapping(current), []
    except (ConfigurationError, TypeError, ValueError, AttributeError):
        return None, ["invalid Microsoft 365 configuration"]
    except Exception:
        # A host/config backend exception must never become a traceback or leak its message.
        return None, ["configuration unavailable"]


def _configuration_response(settings: Settings | None) -> dict[str, Any]:
    if settings is None:
        return {
            "authentication_mode": "application",
            "capabilities": {},
            "tenant_id_configured": False,
            "client_id_configured": False,
            "user_id_configured": False,
        }
    return {
        "authentication_mode": settings.authentication_mode,
        "capabilities": {service: dict(operations) for service, operations in settings.capabilities.items()},
        "tenant_id_configured": bool(settings.tenant_id.strip()),
        "client_id_configured": bool(settings.client_id.strip()),
        "user_id_configured": bool(settings.user_id.strip()),
    }


def _error(status: int, message: str) -> JSONResponse:
    return JSONResponse(status_code=status, content={"error": message})


def _strict_settings(body: Any) -> Settings:
    if not isinstance(body, dict):
        raise ConfigurationError("request body must be a JSON object")
    unknown = set(body) - _ALLOWED_FIELDS
    if unknown:
        raise ConfigurationError("unknown configuration field")
    missing = _ALLOWED_FIELDS - set(body)
    if missing:
        raise ConfigurationError("configuration fields are required")
    for name in ("tenant_id", "client_id", "user_id", "authentication_mode"):
        if type(body[name]) is not str:
            raise ConfigurationError("configuration values have invalid types")
    if type(body["capabilities"]) is not dict:
        raise ConfigurationError("capabilities must be a mapping")
    return Settings.from_mapping(body)


def _save_settings(settings: Settings) -> None:
    config = deepcopy(load_config() or {})
    if not isinstance(config, dict):
        raise ConfigurationError("configuration is not an object")
    settings_dict = {
        "tenant_id": settings.tenant_id,
        "client_id": settings.client_id,
        "user_id": settings.user_id,
        "authentication_mode": settings.authentication_mode,
        "capabilities": {service: dict(ops) for service, ops in settings.capabilities.items()},
    }
    node = config
    for key in _PLUGIN_PATH[:-1]:
        existing = node.get(key)
        if not isinstance(existing, dict):
            existing = {}
            node[key] = existing
        node = existing
    node[_PLUGIN_PATH[-1]] = settings_dict
    save_config(config)


def _save_capabilities(raw_capabilities: Any) -> dict[str, dict[str, bool]]:
    """Validate and save only the operation flags, preserving IDs and other settings."""
    validated = Settings.from_mapping({"capabilities": raw_capabilities})
    capabilities = {service: dict(operations) for service, operations in validated.capabilities.items()}

    config = deepcopy(load_config() or {})
    if not isinstance(config, dict):
        raise ConfigurationError("configuration is not an object")
    node = config
    for key in _PLUGIN_PATH[:-1]:
        existing = node.get(key)
        if existing is None:
            existing = {}
            node[key] = existing
        if not isinstance(existing, dict):
            raise ConfigurationError("configuration is not an object")
        node = existing
    current = node.get(_PLUGIN_PATH[-1])
    if current is None:
        current = {}
    if not isinstance(current, dict):
        raise ConfigurationError("plugin settings are not an object")
    updated = deepcopy(current)
    updated["capabilities"] = capabilities
    node[_PLUGIN_PATH[-1]] = updated
    save_config(config)
    return capabilities


# Fixed, bounded collection reads. No client-supplied Graph arguments or targets.
_GRAPH_CHECKS = {
    "sharepoint.list_sites": False,
    "teams.list_teams": True,
    "todo.list_task_lists": True,
}


def _check_graph_access(settings: Settings | None, key: str) -> str:
    if settings is None or settings.authentication_mode != "application":
        return "unavailable"
    service, operation = key.split(".", 1)
    definition = OPERATION_REGISTRY.get(key)
    if (definition is None or definition.write or operation not in settings.selected(service)
            or not operation_status(settings.authentication_mode, service, operation).executable):
        return "unavailable"
    args = {"action": operation}
    if key != "teams.list_teams":  # joinedTeams does not accept a top argument.
        args["top"] = 1
    if _GRAPH_CHECKS[key]:
        if not settings.user_id.strip():
            return "unavailable"
        args["user_id"] = settings.user_id.strip()
    try:
        dispatch = import_module(f"{_package}.registration")
        if dispatch.check_operation_arguments(settings, service=service, arguments=args) is not None:
            return "unavailable"
        result = json.loads(dispatch.service_tool_handler(service, args, settings=settings))
        if (result.get("operation") == key and result.get("status") == "succeeded"
                and result.get("continuation", {}).get("pages_fetched", 0) > 0):
            return "passed"
        if result.get("error") in {"permission_denied", "authentication_required"}:
            return result["error"]
    except Exception:
        # Never pass Graph content, exception details, or identity data to Desktop.
        return "failed"
    return "failed"


router = APIRouter() if APIRouter is not None else None


if router is not None:
    @router.get("/configuration")
    async def get_configuration() -> dict[str, Any]:
        settings, _ = _settings_from_config()
        return _configuration_response(settings)

    @router.put("/configuration")
    async def put_configuration(request: Request) -> Any:
        try:
            body = await request.json()
            settings = _strict_settings(body)
            _save_settings(settings)
        except (ConfigurationError, TypeError, ValueError):
            return _error(400, "invalid configuration")
        except Exception:
            return _error(400, "configuration could not be saved")
        return _configuration_response(settings)

    @router.put("/configuration/capabilities")
    async def put_capabilities(request: Request) -> Any:
        try:
            body = await request.json()
            if not isinstance(body, dict) or set(body) != {"capabilities"}:
                raise ConfigurationError("request body must contain only capabilities")
            capabilities = _save_capabilities(body["capabilities"])
        except (ConfigurationError, TypeError, ValueError):
            return _error(400, "invalid capabilities")
        except Exception:
            return _error(400, "capabilities could not be saved")
        return {"capabilities": capabilities}

    @router.get("/capabilities")
    async def get_capabilities() -> dict[str, Any]:
        settings, _ = _settings_from_config()
        mode = settings.authentication_mode if settings else "application"
        rows = []
        for key, definition in OPERATION_REGISTRY.items():
            status = operation_status(mode, definition.service, definition.operation)
            rows.append({
                "key": key,
                "service": definition.service,
                "operation": definition.operation,
                **operation_permissions(definition, mode),
                "write": definition.write,
                "status": asdict(status),
            })
        return {"authentication_mode": mode, "operations": rows}

    @router.get("/preflight")
    async def get_preflight() -> Any:
        settings, errors = _settings_from_config()
        try:
            return build_preflight(settings, configuration_errors=errors)
        except Exception:
            return _error(400, "preflight unavailable")

    @router.post("/graph-access")
    async def test_graph_access(request: Request) -> Any:
        try:
            body = await request.json()
        except ValueError:
            return _error(400, "invalid Graph access check")
        if not isinstance(body, dict) or set(body) != {"operation"}:
            return _error(400, "invalid Graph access check")
        key = body["operation"]
        if not isinstance(key, str) or key not in _GRAPH_CHECKS:
            return _error(400, "unsupported Graph access check")
        settings, _ = _settings_from_config()
        return {"operation": key, "status": await run_in_threadpool(_check_graph_access, settings, key)}


def create_app() -> Any:
    if FastAPI is None or router is None:  # pragma: no cover
        raise RuntimeError("FastAPI is required to create the dashboard API")
    app = FastAPI(title="Microsoft 365 dashboard API", docs_url=None, redoc_url=None)
    app.include_router(router)
    return app


app = create_app() if FastAPI is not None else None
