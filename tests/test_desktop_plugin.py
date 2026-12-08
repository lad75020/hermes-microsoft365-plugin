from pathlib import Path
import subprocess


PLUGIN = Path(__file__).parents[1] / "microsoft365" / "desktop" / "plugin.js"


def test_desktop_shell_uses_sanitized_dashboard_queries_and_is_registered():
    source = PLUGIN.read_text(encoding="utf-8")
    assert "ROUTES_AREA" in source
    assert "SIDEBAR_NAV_AREA" in source
    assert "PALETTE_AREA" in source
    assert "'/microsoft365'" in source or '"/microsoft365"' in source
    for text in ("Microsoft 365", "does not contact Microsoft", "Delegated", "Application"):
        assert text in source
    assert 'children: "Alpha"' not in source
    assert "useQuery" in source
    for endpoint in ("/configuration", "/capabilities", "/preflight"):
        assert f'"{endpoint}"' in source
    assert "ctx.rest" in source
    assert "isCapabilitiesResponse" in source
    assert "isConfigurationResponse" in source
    assert "isPreflightResponse" in source
    assert "ctx.host" not in source
    assert "host.navigate" in source
    assert "access_token" not in source
    assert "client_secret" not in source
    assert "fake" not in source.lower()
    assert "CAPABILITIES =" not in source
    assert "access_token" not in source
    assert "client_secret" not in source


def test_permission_helper_renders_truthful_sanitized_capability_details():
    source = PLUGIN.read_text(encoding="utf-8")
    for text in (
        "sanitizeCapabilityRow", "CapabilityHelper", 'jsx("details",', 'jsx("summary",',
        "Configured mode", "Executable", "Authentication status",
        "Implementation status", "capabilityChecklist", "readOnly: true", "textarea",
    ):
        assert text in source
    assert "write; host approval required" in source
    assert "does not confirm admin consent" in source
    assert "row.permissions" in source
    assert "row.service" in source
    assert "row.operation" in source
    assert "row.write" in source
    assert "row.status" in source


def test_permission_helper_labels_display_and_checklist_by_permission_kind():
    source = PLUGIN.read_text(encoding="utf-8")
    helpers = source[source.index("function textStyle"):source.index("function Microsoft365Page")]
    script = """
const assert = require('node:assert/strict');
const jsx = (type, props) => ({ type, ...props });
""" + helpers + """
for (const [mode, kind, permission, label] of [
  ['application', 'application_role', 'Chat.Read.All', 'Application roles'],
  ['delegated', 'delegated_scope', 'Chat.Read', 'Delegated scopes'],
]) {
  const item = {
    service: 'teams', operation: 'read_chat_messages', permissions: [permission],
    permission_kind: kind, write: false, status: {},
  };
  const panel = CapabilityHelper({item, mode}).children[1].children;
  const expected = `${label}: ${permission}`;
  assert(panel.some(element => element.children === expected));
  const checklist = panel.find(element => element.type === 'label').children[1].value;
  assert(checklist.split('\\n').includes(expected));
}
"""
    result = subprocess.run(["node", "-"], input=script, capture_output=True, text=True, check=False)
    assert result.returncode == 0, result.stderr


def test_permission_helper_does_not_render_identifiers_or_claim_approval():
    source = PLUGIN.read_text(encoding="utf-8")
    helper = source[source.index("function sanitizeCapabilityRow"):source.index("const IDENTITY_FIELDS")]
    for forbidden in (
        "tenant_id", "client_id", "user_id", "access_token", "client_secret",
        "admin-consent", "admin consent granted", "approval complete", "consent has been granted",
        "OAuth", "Graph call",
    ):
        assert forbidden.lower() not in helper.lower()
    assert "item.key" not in helper
    assert "status.remote_verification" not in helper


def test_wizard_has_explicit_progression_gates_for_each_step():
    source = PLUGIN.read_text(encoding="utf-8")
    assert "function canAdvanceFromStep" in source
    assert "capabilities.isLoading" in source
    assert "capabilities.isError" in source
    assert "capabilities.data.operations.length > 0" in source
    assert "draft.mode" not in source
    assert "configuration.isLoading" in source
    assert "configuration.isError" in source
    assert "configuration.data" in source
    assert "preflight.isLoading" in source
    assert "preflight.isError" in source
    assert "preflight.data.locally_ready === true" in source
    assert "canAdvanceFromStep(draft.step" in source


def test_wizard_navigation_is_honest_and_completion_is_local_only():
    source = PLUGIN.read_text(encoding="utf-8")
    assert "disabled: index > draft.step" in source
    assert "aria-live" in source
    assert "Complete local review" in source
    assert "tenant consent" not in source.lower()
    assert "consentimento do tenant" not in source.lower()
    assert "sucesso remoto" not in source.lower()
    assert "success" not in source.replace("var(--ui-success)", "").lower()


def test_capabilities_load_from_configuration_and_save_through_scoped_api():
    source = PLUGIN.read_text(encoding="utf-8")
    for text in (
        "selectedOperationsFromConfiguration", "configuration.data.capabilities",
        "capabilitiesFromSelection", 'ctx.rest("/configuration/capabilities"',
        'method: "PUT"', "Save capabilities", "configuration.refetch()", "preflight.refetch()",
    ):
        assert text in source
    assert "ctx.storage.set(key, { step: draft.step })" in source
    assert "ctx.storage.set(key, { step: draft.step, mode:" not in source


def test_continue_displays_next_step_and_completes_local_review():
    source = PLUGIN.read_text(encoding="utf-8")
    script = """
const assert = require('node:assert/strict');
const jsx = (type, props) => ({type, ...props});
const Badge = 'badge', Button = 'button';
const host = {state: {}};
const state = [];
let cursor = 0;
const useEffect = () => {};
const useRef = (initial) => useState({current: initial})[0];
function useState(initial) {
  const index = cursor++;
  if (!(index in state)) state[index] = initial;
  return [state[index], (value) => {
    state[index] = typeof value === 'function' ? value(state[index]) : value;
  }];
}
const fixtures = {
  '/configuration': {authentication_mode: 'application', capabilities: {}, tenant_id_configured: true},
  '/capabilities': {authentication_mode: 'application', operations: [
    {service: 'outlook', operation: 'search', permissions: [], status: {executable: true}},
  ]},
  '/preflight': {locally_ready: false},
};
const useQuery = ({queryKey}) => ({data: fixtures[queryKey.at(-1)]});
""" + source[source.index("const STORAGE_KEY"):source.index("export default")] + """
const ctx = {rest: () => assert.fail('Navigation must not send a request')};
const render = () => { cursor = 0; return Microsoft365Page({ctx}); };
function nodes(tree) {
  if (Array.isArray(tree)) return tree.flatMap(nodes);
  if (tree && typeof tree === 'object') return [tree, ...nodes(tree.children)];
  return [];
}
const control = (label) => nodes(render()).find(node => node.type === Button && node.children === label);
const sections = () => nodes(render()).filter(node => node.type === Section).map(node => node.title);
function click(label) {
  const button = control(label);
  assert(button && !button.disabled, `${label} must be enabled`);
  button.onClick();
}
click('Continue');
assert.deepEqual(sections(), ['Entra conf'], 'Continue must replace the Features panel');
const entra = nodes(render()).find(node => node.type === Section);
assert(nodes(render()).some(node => node['aria-current'] === 'step' && node.children === '2. Entra conf'));
const reminders = nodes(entra).filter(node => node.type === 'li').map(node => node.children);
for (const reminder of ['App registrations', 'Microsoft Graph → Application permissions', 'Grant admin consent', 'Authorisation Check']) {
  assert(reminders.some(text => text.includes(reminder)));
}
assert(!nodes(entra).some(node => node.type === Button || node.type === 'input'));
click('Previous');
assert(sections().includes('Available capabilities'));
click('Continue');
click('Continue');
assert.deepEqual(sections(), ['Identity']);
assert(nodes(render()).some(node => node.type === IdentityForm));
click('Continue');
assert.deepEqual(sections(), ['Authorisation Check']);
assert(nodes(render()).some(node => node.type === LocalGraphChecks));
click('Continue');
assert.deepEqual(sections(), ['Review']);
assert.equal(control('Complete local review').disabled, true);
fixtures['/preflight'].locally_ready = true;
click('Complete local review');
assert(nodes(render()).some(node => node.role === 'status' && node.children === 'Local review complete.'));

state.length = 0;
const calls = [];
const probe = () => {
  cursor = 0;
  return nodes(LocalGraphChecks({ctx: {rest: async (...args) => {
    calls.push(args);
    return {permissions: [
      {permission: 'Mail.Send', status: 'granted', operations: ['outlook.send']},
      {permission: 'Sites.Read.All', status: 'not_granted', operations: ['sharepoint.list_sites']},
      {permission: 'Tasks.Read.All', status: 'unknown', operations: ['todo.list_task_lists']},
    ]};
  }}}));
};
const graphPanel = probe();
const button = graphPanel.find(node => node.children === 'Test Microsoft Graph access');
assert(button && !button.disabled);
assert.deepEqual(graphPanel.map(node => node.type), ['div', Button]);
assert.deepEqual(calls, []);
button.onClick().then(() => {
  assert.deepEqual(calls, [['/graph-access', {method: 'POST', body: {}, timeoutMs: 60000}]]);
  const after = probe();
  assert(after.some(node => node.type === 'table'));
  const cells = after.filter(node => node.type === 'td').map(node => node.children);
  assert.deepEqual([cells[0].role, cells[0]['aria-label'], cells[0].children, cells[0].style.color],
    ['img', 'Granted', '✓', 'var(--ui-success)']);
  assert.deepEqual([cells[2].role, cells[2]['aria-label'], cells[2].children, cells[2].style.color],
    ['img', 'Not granted', '✕', 'var(--destructive)']);
  assert.equal(cells[4], 'Unknown');
}).catch(error => { console.error(error); process.exitCode = 1; });
"""
    result = subprocess.run(["node", "-"], input=script, capture_output=True, text=True, check=False)
    assert result.returncode == 0, result.stderr


def test_identity_form_saves_only_changed_ids_to_the_active_profile():
    source = PLUGIN.read_text(encoding="utf-8")
    script = """
const assert = require('node:assert/strict');
const jsx = (type, props) => ({type, ...props});
const Button = 'button', QueryMessage = 'query-message', Section = 'section';
const ROUTES_AREA = 'routes', SIDEBAR_NAV_AREA = 'sidebar', PALETTE_AREA = 'palette';
let profile = 'fixture', cursor = 0, refreshed = 0;
const state = [], calls = [];
function useState(initial) {
  const i = cursor++;
  if (!(i in state)) state[i] = initial;
  return [state[i], value => state[i] = typeof value === 'function' ? value(state[i]) : value];
}
const useRef = initial => useState({current: initial})[0];
const host = {state: {profile: {get: () => profile}}, request: async (...args) => {
  calls.push(args);
  return {ok: true, written: ['client_id']};
}};
const configuration = {data: {tenant_id_configured: true}, refetch: async () => ++refreshed};
const useDashboardQuery = () => configuration;
const isConfigurationResponse = () => true;
""" + source[source.index("const IDENTITY_FIELDS"):source.index("function Microsoft365Page")] + "\nconst plugin = " + source[source.index("export default") + len("export default"):] + """
let settingsPage;
plugin.register({register() {}, registerSettingsPage: page => settingsPage = page});
assert.equal(settingsPage.title, 'Microsoft 365');
assert.equal(settingsPage.render().type, ScopedDashboard);
assert.equal(settingsPage.render().page, IdentitySettingsPage);
assert.equal(IdentitySettingsPage({ctx: {}}).children.type, IdentityForm);
const form = () => { cursor = 0; return IdentityForm({configuration}); };
const field = name => form().children.find(node => node?.type === 'label' && node.children[0].children === name).children[1];
const event = {preventDefault() {}};
(async () => {
  assert.equal(field('Tenant ID').placeholder, 'Configured (unchanged)');
  await form().onSubmit(event);
  assert.equal(calls.length, 0);
  field('Client ID').onChange({target: {value: ' fixture-client '}});
  const pending = form();
  profile = 'other';
  await pending.onSubmit(event);
  assert.equal(calls.length, 0);
  profile = 'fixture';
  await form().onSubmit(event);
  assert.deepEqual(calls, [['plugins.manage', {action: 'settings', key: 'microsoft365', profile: 'fixture', values: {client_id: 'fixture-client'}}]]);
  assert.equal(refreshed, 1);
  assert.equal(field('Client ID').value, '');
  assert(form().children.some(node => node?.children === 'Identity settings saved.'));
})().catch(error => { console.error(error); process.exitCode = 1; });
"""
    result = subprocess.run(["node", "-"], input=script, capture_output=True, text=True, check=False)
    assert result.returncode == 0, result.stderr


def test_capability_save_uses_configured_selection_and_disables_unsupported_operations():
    source = PLUGIN.read_text(encoding="utf-8")
    helpers = source[source.index("function stableOperationId"):source.index("function safeText")]
    script = """
const assert = require('node:assert/strict');
const MAX_SELECTED_OPERATIONS = 64;
function isRecord(value) { return value !== null && typeof value === 'object' && !Array.isArray(value); }
""" + helpers + """
const rows = [
  {service: 'sharepoint', operation: 'list_sites', status: {executable: true}},
  {service: 'teams', operation: 'send_messages', status: {executable: false}},
];
const selected = selectedOperationsFromConfiguration(
  {sharepoint: {list_sites: true}, teams: {send_messages: true}}, rows,
);
assert.deepEqual(selected, [stableOperationId('sharepoint', 'list_sites')]);
assert.deepEqual(capabilitiesFromSelection(rows, selected), {
  sharepoint: {list_sites: true}, teams: {send_messages: false},
});
"""
    result = subprocess.run(["node", "-"], input=script, capture_output=True, text=True, check=False)
    assert result.returncode == 0, result.stderr
    assert "disabled: unavailable" in source


def test_permission_helper_preserves_honest_query_states():
    source = PLUGIN.read_text(encoding="utf-8")
    assert "Loading capabilities…" in source
    assert "Could not load capabilities." in source
    assert "No capabilities were published by the dashboard." in source
    assert "query.data.operations.length === 0" in source


def test_capability_scope_isolates_cache_drafts_and_late_reads():
    source = PLUGIN.read_text(encoding="utf-8")
    script = """
const assert = require('node:assert/strict');
let profile = 'alpha', connection = 'one', state, refresh;
const host = {state: {
  profile: {get: () => profile, listen: callback => { refresh = callback; }},
  connectionId: {get: () => connection, listen: callback => { refresh = callback; }},
}};
const useState = initial => [state ?? initial, value => { state = value; }];
const useEffect = effect => effect();
const useQuery = options => options;
const jsx = (type, props, key) => ({type, props, key});
const STORAGE_KEY = 'draft';
""" + source[source.index("function useDashboardQuery"):source.index("function canAdvanceFromStep")] + source[
        source.index("function storageName"):source.index("function textStyle")
    ] + source[source.index("function identityScope"):source.index("function IdentityForm")] + """
(async () => {
  let release;
  const calls = [];
  const ctx = {rest: async (...args) => {
    calls.push(args);
    return new Promise(resolve => { release = resolve; });
  }};
  const first = ScopedDashboard({page: 'wizard', ctx});
  const query = useDashboardQuery(ctx, '/configuration', Boolean, first.key);
  const read = query.queryFn();
  assert.equal(calls[0][1].profile, 'alpha');
  connection = 'two'; refresh();
  const second = ScopedDashboard({page: 'wizard', ctx});
  assert.notEqual(first.key, second.key);
  assert.notEqual(storageName(first.key), storageName(second.key));
  assert.notDeepEqual(query.queryKey, useDashboardQuery(ctx, '/configuration', Boolean, second.key).queryKey);
  release({capabilities: {}});
  await assert.rejects(read, /scope changed/);
  await assert.rejects(query.queryFn(), /scope changed/);
  assert.equal(calls.length, 1);
  profile = 'beta'; refresh();
  assert.notEqual(second.key, ScopedDashboard({page: 'wizard', ctx}).key);
})().catch(error => { console.error(error); process.exitCode = 1; });
"""
    result = subprocess.run(["node", "-"], input=script, capture_output=True, text=True, check=False)
    assert result.returncode == 0, result.stderr


def test_capability_save_uses_loaded_scope_and_discards_late_result():
    source = PLUGIN.read_text(encoding="utf-8")
    script = """
const assert = require('node:assert/strict');
let profile = 'alpha', connection = 'one', resolveSave;
const host = {state: {profile: {get: () => profile}, connectionId: {get: () => connection}}};
const scope = JSON.stringify(['one', 'alpha']);
const active = {current: true}, saveInFlight = {current: false};
const canSaveCapabilities = true;
const capabilityRows = [], draft = {selected: []};
const capabilitiesFromSelection = () => ({outlook: {search: true}});
const isCapabilitiesSaveResponse = value => Boolean(value.capabilities);
const setSavingCapabilities = () => {}, setCapabilitiesMessage = () => {};
const updates = [];
const setDraft = () => updates.push('draft');
const setDraftDirty = () => updates.push('dirty');
const configuration = {refetch: () => updates.push('configuration')};
const preflight = {refetch: () => updates.push('preflight')};
const calls = [];
const ctx = {rest: (...args) => { calls.push(args); return new Promise(resolve => { resolveSave = resolve; }); }};
""" + source[source.index("function identityScope"):source.index("function ScopedDashboard")] + source[
        source.index("  const saveCapabilities ="):source.index('  return jsx("main"')
    ] + """
(async () => {
  connection = 'two';
  await saveCapabilities();
  connection = 'one'; profile = 'beta';
  await saveCapabilities();
  assert.deepEqual(calls, []);
  profile = 'alpha';
  const pending = saveCapabilities();
  assert.deepEqual(calls, [['/configuration/capabilities', {
    method: 'PUT', profile: 'alpha', body: {capabilities: {outlook: {search: true}}},
  }]]);
  connection = 'two';
  resolveSave({capabilities: {outlook: {search: true}}});
  await pending;
  assert.deepEqual(updates, []);
  connection = 'one';
  const sameScope = saveCapabilities();
  resolveSave({capabilities: {outlook: {search: true}}});
  await sameScope;
  assert.deepEqual(updates, ['draft', 'dirty', 'configuration', 'preflight']);
})().catch(error => { console.error(error); process.exitCode = 1; });
"""
    result = subprocess.run(["node", "-"], input=script, capture_output=True, text=True, check=False)
    assert result.returncode == 0, result.stderr


def test_preflight_renders_bounded_local_diagnostic_details_and_ready_state():
    source = PLUGIN.read_text(encoding="utf-8")
    for text in (
        "sanitizePreflightItems", "PreflightDetails", "configuration_errors", "missing",
        "Requirements reported by the dashboard", "Missing requirements",
        "Local configuration errors", "do not prove access to the Microsoft tenant",
        "No outstanding local requirements were reported by the dashboard",
    ):
        assert text in source
    assert "slice(0, PREFLIGHT_ITEM_LIMIT)" in source
    assert "data.configuration_errors" in source
    assert "data.missing" in source


def test_preflight_details_do_not_leak_identifiers_exceptions_or_claim_remote_access():
    source = PLUGIN.read_text(encoding="utf-8")
    details = source[source.index("function sanitizePreflightItems"):source.index("const GRAPH_CHECK_STATUS")]
    for forbidden in (
        "tenant_id", "client_id", "user_id", "access_token", "client_secret",
        "exception", "stack", "OAuth", "Graph", "tenant access",
    ):
        assert forbidden.lower() not in details.lower()
    assert "remote_verification" not in details
    assert "does not contact Microsoft or verify tenant access" in source


def test_desktop_plugin_parses_without_node_dependencies():
    result = subprocess.run(
        ["node", "--check", str(PLUGIN)],
        capture_output=True,
        text=True,
        check=False,
    )
    assert result.returncode == 0, result.stderr


def test_capability_catalog_renders_bounded_accessible_local_selection():
    source = PLUGIN.read_text(encoding="utf-8")
    for text in (
        "stableOperationId", "MAX_SELECTED_OPERATIONS", "type: \"checkbox\"",
        "aria-label", "selectedCount", "ctx.storage.set", "groupCapabilities",
        "read operation", "Write operation",
    ):
        assert text in source
    assert "selected: boundedSelected(draft.selected)" in source
    assert 'ctx.rest("/configuration/capabilities"' in source
    assert "fetch(" not in source.replace("refetch(", "")


def test_capability_selection_never_persists_raw_identifiers_and_labels_writes():
    source = PLUGIN.read_text(encoding="utf-8")
    helper = source[source.index("function stableOperationId"):source.index("const GRAPH_CHECK_STATUS")]
    for forbidden in ("tenant_id", "client_id", "user_id", "access_token", "client_secret", "OAuth", "Graph"):
        assert forbidden.lower() not in helper.lower()
    assert "row.write" in helper
    assert "slice(0, MAX_SELECTED_OPERATIONS)" in source
    # Writes are selectable now, and the label says what selecting one means.
    assert "Write operation" in source
    assert "host approval" in source
