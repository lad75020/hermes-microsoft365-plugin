"""Directory evidence uses real SDK builders and an offline execution double."""
from types import SimpleNamespace as NS
from uuid import UUID
from urllib.parse import urlsplit

import pytest
from msgraph import GraphServiceClient
from microsoft365.contract import Settings
from tests.test_sdk_contract import StrictTransportAdapter

GRAPH = '00000003-0000-0000-c000-000000000000'
CLIENT = '11111111-1111-1111-1111-111111111111'
RESOURCE = '22222222-2222-2222-2222-222222222222'
PRINCIPAL = '33333333-3333-3333-3333-333333333333'
ROLE = '44444444-4444-4444-4444-444444444444'


def fixture(monkeypatch, assignments=None, roles=None):
    from microsoft365 import directory_grants as dg
    client = GraphServiceClient(request_adapter=StrictTransportAdapter())
    calls = []
    pages = [NS(value=[NS(id=RESOURCE, app_id=GRAPH, app_roles=roles if roles is not None else [
        NS(id=UUID(ROLE), value='Mail.Send', is_enabled=True, allowed_member_types=['Application'])])], odata_next_link=None),
        NS(value=[NS(id=PRINCIPAL, app_id=CLIENT)], odata_next_link=None),
        NS(value=assignments if assignments is not None else [NS(resource_id=UUID(RESOURCE), principal_id=UUID(PRINCIPAL), app_role_id=UUID(ROLE))], odata_next_link=None)]
    monkeypatch.setattr(dg, 'create_graph_client', lambda settings: client)
    def execute(builder, **kwargs):
        request = builder.to_get_request_information(kwargs.get('configuration'))
        assert kwargs['method'] == 'GET'
        calls.append(request)
        if urlsplit(request.url).path.endswith('/appRoleAssignments') and '%24filter' in request.query_parameters:
            raise RuntimeError('Graph rejects a filter on this relationship')
        page = pages.pop(0)
        if isinstance(page, Exception):
            raise page
        return page
    monkeypatch.setattr(dg, 'execute_request', execute)
    return dg, calls, pages


def test_write_grant_metadata_uses_real_directory_builders(monkeypatch):
    dg, calls, _ = fixture(monkeypatch)
    assert dg.check_grants(Settings(client_id=CLIENT, tenant_id='tenant'), 'outlook.send') == 'grant_found'
    assert [urlsplit(r.url).path for r in calls] == ['/servicePrincipals', '/servicePrincipals', f'/servicePrincipals/{PRINCIPAL}/appRoleAssignments']
    assert calls[0].query_parameters['%24filter'] == f"appId eq '{GRAPH}'"
    assert '%24filter' not in calls[2].query_parameters


def test_unrelated_resource_cannot_supply_grant(monkeypatch):
    dg, _, _ = fixture(monkeypatch, assignments=[NS(resource_id=UUID(CLIENT), principal_id=UUID(PRINCIPAL), app_role_id=UUID(ROLE))])
    assert dg.check_grants(Settings(client_id=CLIENT), 'outlook.send') == 'grant_missing'


@pytest.mark.parametrize('bad', ['denied', 'null', 'foreign_link', 'missing_role', 'unmapped', 'disabled_role'])
def test_incomplete_or_denied_evidence_is_unknown(monkeypatch, bad):
    dg, calls, pages = fixture(monkeypatch)
    if bad == 'denied': pages[2] = RuntimeError('private-token-and-identity')
    if bad == 'null': pages[2].value = None
    if bad == 'foreign_link': pages[2].odata_next_link = 'https://evil.example/steal'
    if bad == 'missing_role': pages[0].value[0].app_roles = None
    if bad == 'unmapped': pages[0].value[0].app_roles = []
    if bad == 'disabled_role': pages[0].value[0].app_roles[0].is_enabled = False
    assert dg.check_grants(Settings(client_id=CLIENT), 'outlook.send') == 'grant_unknown'
    assert len(calls) <= 3


def test_complete_empty_assignments_are_missing(monkeypatch):
    dg, _, _ = fixture(monkeypatch, assignments=[])
    assert dg.check_grants(Settings(client_id=CLIENT), 'outlook.send') == 'grant_missing'


def test_batch_checks_all_saved_permissions_once(monkeypatch):
    dg, calls, pages = fixture(monkeypatch)
    pages[0].value[0].app_roles.append(NS(
        id=UUID('55555555-5555-5555-5555-555555555555'), value='Sites.Read.All',
        is_enabled=True, allowed_member_types=['Application'],
    ))
    settings = Settings(client_id=CLIENT, capabilities={
        'outlook': {'send': True}, 'sharepoint': {'list_sites': True, 'list_lists': True},
        'teams': {'list_teams': True},
    })
    assert dg.check_configured_grants(settings) == [
        {'permission': 'Mail.Send', 'status': 'granted', 'operations': ['outlook.send']},
        {'permission': 'Sites.Read.All', 'status': 'not_granted', 'operations': ['sharepoint.list_lists', 'sharepoint.list_sites']},
        {'permission': 'Team.ReadBasic.All', 'status': 'unknown', 'operations': ['teams.list_teams']},
    ]
    assert len(calls) == 3


def test_batch_does_not_authenticate_for_empty_or_delegated_selection(monkeypatch):
    from microsoft365 import directory_grants as dg
    monkeypatch.setattr(dg, 'create_graph_client', lambda settings: pytest.fail('must not authenticate'))
    assert dg.check_configured_grants(Settings()) == []
    assert dg.check_configured_grants(Settings(authentication_mode='delegated', capabilities={
        'teams': {'list_teams': True, 'search_messages': True},
    })) == [{'permission': 'Team.ReadBasic.All', 'status': 'unknown', 'operations': ['teams.list_teams']}]


def test_delegated_does_not_expand_scopes_or_create_client(monkeypatch):
    dg, calls, _ = fixture(monkeypatch)
    monkeypatch.setattr(dg, 'create_graph_client', lambda settings: pytest.fail('must not authenticate'))
    assert dg.check_grants(Settings(authentication_mode='delegated'), 'outlook.send') == 'unavailable'
    assert calls == []


def next_link(**changes):
    from urllib.parse import urlencode
    query = {'$select': 'resourceId,principalId,appRoleId', '$top': '100', '$skiptoken': 'next'}
    query.update(changes)
    return f'https://graph.microsoft.com/v1.0/servicePrincipals/{PRINCIPAL}/appRoleAssignments?' + urlencode(query)


def test_safe_pagination_completes_before_reporting_found(monkeypatch):
    dg, calls, pages = fixture(monkeypatch, assignments=[])
    pages[2].odata_next_link = next_link()
    pages.append(NS(value=[NS(resource_id=UUID(RESOURCE), principal_id=UUID(PRINCIPAL), app_role_id=UUID(ROLE))], odata_next_link=None))
    assert dg.check_grants(Settings(client_id=CLIENT), 'outlook.send') == 'grant_found'
    assert len(calls) == 4
    assert calls[-1].url == next_link()


@pytest.mark.parametrize('case', ['changed_filter', 'extra_query', 'cycle', 'page_cap'])
def test_unsafe_or_bounded_pagination_is_unknown(monkeypatch, case):
    dg, calls, pages = fixture(monkeypatch, assignments=[])
    link = next_link()
    if case == 'changed_filter': link = next_link(**{'$filter': f"resourceId eq '{CLIENT}'"})
    if case == 'extra_query': link = next_link(**{'$expand': 'owners'})
    pages[2].odata_next_link = link
    if case == 'cycle': pages.append(NS(value=[], odata_next_link=link))
    if case == 'page_cap':
        monkeypatch.setattr(dg, 'MAX_PAGES', 1)
    assert dg.check_grants(Settings(client_id=CLIENT), 'outlook.send') == 'grant_unknown'
    assert len(calls) == (4 if case == 'cycle' else 3)


def test_all_registry_permissions_required_without_alternatives(monkeypatch):
    dg, _, _ = fixture(monkeypatch)
    assert dg.check_grants(Settings(client_id=CLIENT), 'sharepoint.list_sites') == 'grant_unknown'


@pytest.mark.parametrize('bad', ['ambiguous', 'wrong_app', 'invalid_id', 'wrong_principal', 'unknown_assignment'])
def test_invalid_identity_or_assignment_evidence_is_unknown(monkeypatch, bad):
    dg, _, pages = fixture(monkeypatch)
    if bad == 'ambiguous': pages[0].value *= 2
    if bad == 'wrong_app': pages[0].value[0].app_id = CLIENT
    if bad == 'invalid_id': pages[1].value[0].id = 'not-an-object-id'
    if bad == 'wrong_principal': pages[2].value[0].principal_id = UUID(CLIENT)
    if bad == 'unknown_assignment': pages[2].value[0].app_role_id = UUID(CLIENT)
    assert dg.check_grants(Settings(client_id=CLIENT), 'outlook.send') == 'grant_unknown'
