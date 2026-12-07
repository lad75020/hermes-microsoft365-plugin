from pathlib import Path
import subprocess


PLUGIN = Path(__file__).parents[1] / "microsoft365" / "desktop" / "plugin.js"


def test_desktop_shell_uses_sanitized_dashboard_queries_and_is_registered():
    source = PLUGIN.read_text(encoding="utf-8")
    assert "ROUTES_AREA" in source
    assert "SIDEBAR_NAV_AREA" in source
    assert "PALETTE_AREA" in source
    assert "'/microsoft365'" in source or '"/microsoft365"' in source
    for text in ("Microsoft 365", "Alpha", "does not contact Microsoft", "Delegated", "Application"):
        assert text in source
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
    helper = source[source.index("function sanitizeCapabilityRow"):source.index("function Microsoft365Page")]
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
    assert 'mode === "application"' in source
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
    assert "success" not in source.lower()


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
    details = source[source.index("function sanitizePreflightItems"):source.index("function Microsoft365Page")]
    for forbidden in (
        "tenant_id", "client_id", "user_id", "access_token", "client_secret",
        "exception", "stack", "OAuth", "Graph", "tenant access",
    ):
        assert forbidden.lower() not in details.lower()
    assert "remote_verification" not in details
    assert "not verified here" in source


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
    helper = source[source.index("function stableOperationId"):source.index("function Microsoft365Page")]
    for forbidden in ("tenant_id", "client_id", "user_id", "access_token", "client_secret", "OAuth", "Graph"):
        assert forbidden.lower() not in helper.lower()
    assert "row.write" in helper
    assert "slice(0, MAX_SELECTED_OPERATIONS)" in source
    # Writes are selectable now, and the label says what selecting one means.
    assert "Write operation" in source
    assert "host approval" in source
