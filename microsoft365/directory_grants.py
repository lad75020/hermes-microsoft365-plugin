"""Read-only directory evidence; never a workload or effective-access test."""
from __future__ import annotations

from urllib.parse import parse_qsl, urlsplit
from uuid import UUID

from kiota_abstractions.base_request_configuration import RequestConfiguration
from msgraph.generated.service_principals.service_principals_request_builder import ServicePrincipalsRequestBuilder
from msgraph.generated.service_principals.item.app_role_assignments.app_role_assignments_request_builder import AppRoleAssignmentsRequestBuilder

from .client import create_graph_client
from .contract import OPERATION_REGISTRY, operation_status, selected_and_executable
from .execution import execute_request, request_information_sender
from .paging import validate_next_link

GRAPH_APP_ID = '00000003-0000-0000-c000-000000000000'
MAX_PAGES = 10
MAX_ITEMS = 1000
PAGE_SIZE = 100


def _id(value) -> str:
    return str(UUID(str(value)))


def _collection(client, builder, query):
    """Complete bounded lookup, with exact path and fixed query continuation validation.

    Only opaque skip tokens / numeric skips may be added by Graph. No arbitrary query,
    resource, origin, or request method can be selected through a continuation.
    """
    configuration = RequestConfiguration(query_parameters=query)
    initial = request_information_sender(builder, method='GET', configuration=configuration)
    path = urlsplit(initial.url).path
    if not path.startswith('/v1.0/'):
        path = '/v1.0' + path
    fixed = dict(parse_qsl(urlsplit(initial.url).query))
    seen = set()
    items = []
    for _ in range(MAX_PAGES):
        page = execute_request(builder, method='GET', configuration=configuration, adapter=client.request_adapter)
        if not isinstance(getattr(page, 'value', None), list):
            raise ValueError('incomplete collection')
        items.extend(page.value)
        if len(items) > MAX_ITEMS:
            raise ValueError('item bound')
        link = getattr(page, 'odata_next_link', None)
        if link is None:
            return items
        validate_next_link(link, expected_paths=[path])
        if len(link) > 16384 or urlsplit(link).path != path:
            raise ValueError('invalid continuation')
        pairs = parse_qsl(urlsplit(link).query, keep_blank_values=True)
        params = dict(pairs)
        if len(pairs) != len(params) or any(params.get(k) != v for k, v in fixed.items()):
            raise ValueError('changed query')
        extra = set(params) - set(fixed)
        if not extra or not extra <= {'$skiptoken', '$skip'}:
            raise ValueError('invalid query')
        if ('$skip' in params and not params['$skip'].isdigit()) or any(not params[k] for k in extra):
            raise ValueError('invalid cursor')
        identity = tuple(sorted(params.items()))
        if identity in seen:
            raise ValueError('cycle')
        seen.add(identity)
        builder = builder.with_url(link)
        if request_information_sender(builder, method='GET').url != link:
            raise ValueError('changed continuation')
        configuration = None
    raise ValueError('page bound')


def _principal(client, app_id, *, roles=False):
    query = ServicePrincipalsRequestBuilder.ServicePrincipalsRequestBuilderGetQueryParameters(
        filter=f"appId eq '{app_id}'", select=['id', 'appId', 'appRoles'] if roles else ['id', 'appId'], top=PAGE_SIZE,
    )
    rows = _collection(client, client.service_principals, query)
    if len(rows) != 1 or _id(rows[0].app_id) != app_id:
        raise ValueError('ambiguous principal')
    _id(rows[0].id)
    return rows[0]


def check_grants(settings, key: str) -> str:
    definition = OPERATION_REGISTRY.get(key)
    if settings is None or definition is None:
        return 'unavailable'
    mode = settings.authentication_mode
    support = definition.support_for(mode)
    if (mode != 'application' or support is None or not support.permissions
            or not operation_status(mode, definition.service, definition.operation).executable):
        return 'unavailable'
    states = _permission_states(settings, support.permissions)
    if 'unknown' in states.values():
        return 'grant_unknown'
    return 'grant_found' if all(state == 'granted' for state in states.values()) else 'grant_missing'


def check_configured_grants(settings) -> list[dict]:
    """Check each distinct permission required by selected executable operations."""
    if settings is None:
        return []
    required_by = {}
    for key, definition in OPERATION_REGISTRY.items():
        if not selected_and_executable(settings, settings.authentication_mode, definition.service, definition.operation):
            continue
        support = definition.support_for(settings.authentication_mode)
        for permission in support.permissions if support is not None else ():
            required_by.setdefault(permission, []).append(key)
    states = _permission_states(settings, required_by)
    return [
        {'permission': permission, 'status': states[permission], 'operations': sorted(required_by[permission])}
        for permission in sorted(required_by)
    ]


def _permission_states(settings, permissions) -> dict[str, str]:
    unknown = dict.fromkeys(permissions, 'unknown')
    if not unknown or settings.authentication_mode != 'application':
        return unknown
    try:
        app_id = _id(settings.client_id)
        client = create_graph_client(settings)
        resource = _principal(client, GRAPH_APP_ID, roles=True)
        principal = _principal(client, app_id)
        resource_id, principal_id = _id(resource.id), _id(principal.id)
        roles = resource.app_roles
        if not isinstance(roles, list):
            return unknown
        role_map = {}
        values = set()
        for role in roles:
            role_id = _id(role.id)
            if role_id in role_map:
                raise ValueError('duplicate role')
            if role.is_enabled is True and isinstance(role.allowed_member_types, list) and 'Application' in role.allowed_member_types:
                if not isinstance(role.value, str) or not role.value:
                    raise ValueError('invalid role')
                role_map[role_id] = role.value
                values.add(role.value)

        query = AppRoleAssignmentsRequestBuilder.AppRoleAssignmentsRequestBuilderGetQueryParameters(
            # Graph can reject resourceId filtering on this relationship. Match the
            # resource locally after reading the bounded, principal-scoped collection.
            select=['resourceId', 'principalId', 'appRoleId'], top=PAGE_SIZE,
        )
        rows = _collection(client, client.service_principals.by_service_principal_id(principal_id).app_role_assignments, query)
        granted = set()
        for row in rows:
            if _id(row.resource_id) != resource_id:
                continue
            if _id(row.principal_id) != principal_id:
                raise ValueError('unexpected principal')
            role_id = _id(row.app_role_id)
            if role_id not in role_map:
                raise ValueError('unmapped assignment')
            granted.add(role_map[role_id])
        return {
            permission: ('granted' if permission in granted else 'not_granted') if permission in values else 'unknown'
            for permission in unknown
        }
    except Exception:
        # Directory denial, auth failure, incomplete data and SDK errors all stay unknown.
        # No identity, Graph payload, exception text or token content crosses this boundary.
        return unknown
