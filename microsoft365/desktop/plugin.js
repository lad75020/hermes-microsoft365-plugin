import { Badge, Button, ROUTES_AREA, SIDEBAR_NAV_AREA, PALETTE_AREA, host, useQuery } from "@hermes/plugin-sdk";
import { useEffect, useRef, useState } from "react";
import { jsx } from "react/jsx-runtime";

const STORAGE_KEY = "microsoft365.desktop-draft";
const STEPS = ["Features", "Entra conf", "Identity", "Authorisation Check", "Review"];
const INITIAL_DRAFT = { step: 0, selected: [] };
const MAX_SELECTED_OPERATIONS = 64;

function isRecord(value) {
  return value !== null && typeof value === "object" && !Array.isArray(value);
}

function isConfigurationResponse(value) {
  return isRecord(value)
    && (value.authentication_mode === "application" || value.authentication_mode === "delegated")
    && isRecord(value.capabilities)
    && typeof value.tenant_id_configured === "boolean"
    && typeof value.client_id_configured === "boolean"
    && typeof value.user_id_configured === "boolean";
}

function isCapabilitiesSaveResponse(value) {
  return isRecord(value) && isRecord(value.capabilities);
}

function isCapabilitiesResponse(value) {
  return isRecord(value)
    && (value.authentication_mode === "application" || value.authentication_mode === "delegated")
    && Array.isArray(value.operations)
    && value.operations.every((item) => isRecord(item)
      && item.permission_kind === (value.authentication_mode === "delegated" ? "delegated_scope" : "application_role")
      && typeof item.service === "string"
      && typeof item.operation === "string"
      && Array.isArray(item.permissions)
      && item.permissions.every((permission) => typeof permission === "string")
      && typeof item.write === "boolean"
      && isRecord(item.status)
      && typeof item.status.auth_status === "string"
      && typeof item.status.implementation_status === "string"
      && typeof item.status.executable === "boolean"
      && typeof item.status.reason === "string");
}

function isPreflightResponse(value) {
  return isRecord(value)
    && typeof value.locally_ready === "boolean"
    && typeof value.remote_verification === "string"
    && (!Array.isArray(value.configuration_errors)
      || value.configuration_errors.every((item) => typeof item === "string"))
    && (!Array.isArray(value.missing) || value.missing.every((item) => typeof item === "string"));
}

function useDashboardQuery(ctx, path, guard, scope = identityScope()) {
  return useQuery({
    queryKey: ["microsoft365", scope, path],
    queryFn: async () => {
      if (identityScope() !== scope) throw new Error("Dashboard scope changed.");
      const profile = JSON.parse(scope)[1];
      const payload = await ctx.rest(path, { method: "GET", ...(profile ? { profile } : {}) });
      if (identityScope() !== scope) throw new Error("Dashboard scope changed.");
      if (!guard(payload)) throw new Error("Invalid dashboard response.");
      return payload;
    },
    retry: false,
  });
}

function canAdvanceFromStep(step, { capabilities, configuration, preflight }) {
  if (step === 0) {
    return !capabilities.isLoading
      && !capabilities.isError
      && capabilities.data
      && Array.isArray(capabilities.data.operations)
      && capabilities.data.operations.length > 0;
  }

  if (step === 2) return !configuration.isLoading && !configuration.isError && Boolean(configuration.data);
  if (step === 3) return !preflight.isLoading && !preflight.isError && Boolean(preflight.data) && preflight.data.locally_ready === true;
  return true;
}

function blockedStepMessage(step, { capabilities, configuration, preflight }) {
  if (step === 0 && (capabilities.isLoading || capabilities.isError || !capabilities.data || capabilities.data.operations.length === 0)) {
    return "Cannot continue: wait for a valid, non-empty capabilities list.";
  }

  if (step === 2 && (configuration.isLoading || configuration.isError || !configuration.data)) {
    return "Cannot continue: configuration must load before proceeding.";
  }
  if (step === 3 && (preflight.isLoading || preflight.isError || !preflight.data || preflight.data.locally_ready !== true)) {
    return "Cannot continue: local preflight must be ready; this does not confirm remote access.";
  }
  return null;
}

function storageName(scope) {
  return `${STORAGE_KEY}.${encodeURIComponent(scope)}`;
}

function textStyle(size, color) {
  return { fontSize: size, color: color || "var(--ui-text-primary)" };
}


function Section({ title, children }) {
  return jsx("section", { style: { marginTop: "24px" }, children: [
    jsx("h2", { style: textStyle("16px"), children: title }), children,
  ] });
}

function QueryMessage({ query, loading, empty, error }) {
  if (query.isLoading) return jsx("p", { style: textStyle("13px", "var(--ui-text-secondary)"), children: loading });
  if (query.isError) return jsx("p", { role: "alert", style: textStyle("13px", "var(--ui-text-secondary)"), children: error });
  if (empty && query.data && Array.isArray(query.data.operations) && query.data.operations.length === 0) return jsx("p", { style: textStyle("13px", "var(--ui-text-secondary)"), children: empty });
  return null;
}

function groupCapabilities(operations) {
  return operations.reduce((groups, item) => {
    const group = groups.find((candidate) => candidate.service === item.service);
    if (group) group.items.push(item);
    else groups.push({ service: item.service, items: [item] });
    return groups;
  }, []);
}

function stableOperationId(service, operation) {
  const normalize = (value) => String(value || "")
    .normalize("NFKD")
    .replace(/[^a-zA-Z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .toLowerCase()
    .slice(0, 64);
  return `operation-${normalize(service)}-${normalize(operation)}`.slice(0, 140);
}

function boundedSelected(value) {
  if (!Array.isArray(value)) return [];
  return [...new Set(value.filter((item) => typeof item === "string" && /^operation-[a-z0-9-]+$/.test(item)))]
    .slice(0, MAX_SELECTED_OPERATIONS);
}

function selectedOperationsFromConfiguration(capabilities, operations) {
  if (!isRecord(capabilities) || !Array.isArray(operations)) return [];
  return boundedSelected(operations
    .filter((item) => item.status.executable === true
      && isRecord(capabilities[item.service])
      && capabilities[item.service][item.operation] === true)
    .map((item) => stableOperationId(item.service, item.operation)));
}

function capabilitiesFromSelection(operations, selected) {
  const selectedIds = new Set(boundedSelected(selected));
  const capabilities = {};
  for (const item of operations) {
    if (!isRecord(item) || typeof item.service !== "string" || typeof item.operation !== "string") continue;
    if (!isRecord(capabilities[item.service])) capabilities[item.service] = {};
    capabilities[item.service][item.operation] = item.status.executable === true
      && selectedIds.has(stableOperationId(item.service, item.operation));
  }
  return capabilities;
}

function safeText(value, fallback = "unknown") {
  if (typeof value !== "string") return fallback;
  return value.replace(/[\u0000-\u001f\u007f]/g, " ").trim().slice(0, 240) || fallback;
}

const PREFLIGHT_ITEM_LIMIT = 8;

function sanitizePreflightItems(value) {
  if (!Array.isArray(value)) return [];
  return value.slice(0, PREFLIGHT_ITEM_LIMIT)
    .map((item) => safeText(item, ""))
    .filter(Boolean);
}

function PreflightDetails({ data }) {
  const configurationErrors = sanitizePreflightItems(data.configuration_errors);
  const missing = sanitizePreflightItems(data.missing);
  const hasDetails = configurationErrors.length > 0 || missing.length > 0;
  const list = (title, items) => items.length ? jsx("div", { children: [
    jsx("strong", { children: title }),
    jsx("ul", { style: { paddingLeft: "18px", marginTop: "8px" }, children: items.map((item, index) => (
      jsx("li", { key: `${title}.${index}`, style: textStyle("13px", "var(--ui-text-secondary)"), children: item })
    )) }),
  ] }) : null;

  return jsx("div", { style: { marginTop: "14px" }, children: [
    jsx("strong", { children: "Requirements reported by the dashboard" }),
    jsx("p", { style: textStyle("12px", "var(--ui-text-secondary)"), children: "These are local/dashboard requirements; they do not prove access to the Microsoft tenant." }),
    hasDetails ? [
      list("Local configuration errors", configurationErrors),
      list("Missing requirements", missing),
    ] : jsx("p", { style: textStyle("13px", "var(--ui-text-secondary)"), children: "No outstanding local requirements were reported by the dashboard; the local environment is ready for review." }),
  ] });
}

function sanitizeCapabilityRow(row, mode) {
  const status = row.status;
  return {
    service: safeText(row.service),
    operation: safeText(row.operation),
    permissions: row.permissions.map((permission) => safeText(permission, "")).filter(Boolean),
    permissionLabel: row.permission_kind === "delegated_scope" ? "Delegated scopes" : "Application roles",
    mode: mode === "delegated" ? "delegated" : "application",
    write: row.write === true,
    authStatus: safeText(status.auth_status),
    implementationStatus: safeText(status.implementation_status),
    executable: status.executable === true,
    reason: safeText(status.reason),
    id: stableOperationId(row.service, row.operation),
  };
}

function capabilityStatusText(row) {
  if (row.write && !row.executable) return "Not enabled: the write operation is withheld and not executable.";
  if (row.executable) return "Executable according to the status reported by the dashboard; this does not confirm admin consent.";
  return `Not executable: ${row.reason}.`;
}

function capabilityChecklist(row) {
  const permissions = row.permissions.length ? row.permissions.join(", ") : "no permissions listed";
  return [
    `Service: ${row.service}`,
    `Operation: ${row.operation}`,
    `${row.permissionLabel}: ${permissions}`,
    `Authentication mode: ${row.mode}`,
    `Write: ${row.write ? "yes (withheld; not enabled)" : "no"}`,
    `Executable: ${row.executable ? "yes" : "no"}`,
    `Authentication status: ${row.authStatus}`,
    `Implementation status: ${row.implementationStatus}`,
    `Reason: ${row.reason}`,
  ].join("\n");
}

function CapabilityHelper({ item, mode }) {
  const row = sanitizeCapabilityRow(item, mode);
  return jsx("details", {
    style: { marginTop: "10px", paddingTop: "10px", borderTop: "1px solid var(--ui-stroke-secondary)" },
    children: [
      jsx("summary", { style: { cursor: "pointer", fontWeight: 600 }, children: "View permissions and checklist" }),
      jsx("div", { style: { paddingTop: "10px" }, children: [
        jsx("p", { style: textStyle("13px"), children: `Configured mode: ${row.mode}` }),
        jsx("p", { style: textStyle("13px"), children: `Executable: ${row.executable ? "yes" : "no"}` }),
        jsx("p", { style: textStyle("13px"), children: capabilityStatusText(row) }),
        jsx("p", { style: textStyle("12px", "var(--ui-text-secondary)"), children: `Authentication status: ${row.authStatus} · implementation: ${row.implementationStatus}` }),
        jsx("p", { style: textStyle("13px"), children: `${row.permissionLabel}: ${row.permissions.length ? row.permissions.join(", ") : "none"}` }),
        jsx("label", { style: { display: "block", ...textStyle("12px", "var(--ui-text-secondary)") }, children: [
          "Copyable checklist",
          jsx("textarea", { readOnly: true, rows: 9, value: capabilityChecklist(row), "aria-label": `Permission checklist for ${row.service} ${row.operation}`, style: { display: "block", width: "100%", marginTop: "6px", resize: "vertical", fontFamily: "inherit" } }),
        ] }),
      ] }),
    ],
  });
}

function CapabilitySelection({ item, mode, selected, onToggle }) {
  // Every executable operation is selectable; a write is labelled with the approval it needs.
  const row = sanitizeCapabilityRow(item, mode);
  const unavailable = row.executable !== true;
  return jsx("label", {
    style: { display: "flex", alignItems: "flex-start", gap: "8px", marginTop: "10px", opacity: unavailable ? 0.6 : 1 },
    children: [
      jsx("input", {
        type: "checkbox",
        checked: selected.includes(row.id),
        disabled: unavailable,
        onChange: () => { if (!unavailable) onToggle(row.id); },
        "aria-label": `${row.service} ${row.operation}${unavailable ? ": unavailable in this authentication mode" : ""}`,
      }),
      jsx("span", { children: row.write
        ? "Write operation: each call requires host approval."
        : "Select this read operation for the local draft" }),
    ],
  });
}

const GRAPH_CHECK_STATUS = { granted: "Granted", not_granted: "Not granted", unknown: "Unknown" };

function LocalGraphChecks({ ctx, scope = identityScope() }) {
  const [results, setResults] = useState(null);
  const [message, setMessage] = useState("");
  const [running, setRunning] = useState(false);
  const inFlight = useRef(false);

  const test = async () => {
    if (inFlight.current || identityScope() !== scope) return;
    inFlight.current = true;
    setRunning(true);
    setResults(null);
    setMessage("");
    try {
      const profile = JSON.parse(scope)[1];
      const result = await ctx.rest("/graph-access", { method: "POST", body: {}, timeoutMs: 60000, ...(profile ? { profile } : {}) });
      if (identityScope() !== scope) return;
      if (!Array.isArray(result?.permissions) || !result.permissions.every((row) =>
        typeof row?.permission === "string" && Object.hasOwn(GRAPH_CHECK_STATUS, row.status)
        && Array.isArray(row.operations) && row.operations.every((key) => typeof key === "string"))) {
        throw new Error("Invalid Graph access check response.");
      }
      setResults(result.permissions);
    } catch {
      if (identityScope() === scope) setMessage("Could not check Graph permissions. No grants were verified.");
    } finally {
      inFlight.current = false;
      setRunning(false);
    }
  };

  const rows = identityScope() === scope ? results : null;
  const cell = { padding: "8px", textAlign: "left", borderBottom: "1px solid var(--ui-stroke-secondary)" };
  return jsx("div", { children: [
    jsx(Button, { onClick: test, disabled: running, children: running ? "Checking…" : "Test Microsoft Graph access" }),
    message ? jsx("p", { role: "alert", children: message }) : null,
    rows?.length ? jsx("div", { style: { overflowX: "auto", marginTop: "16px" }, children: [
      jsx("p", { role: "status", children: "These are exact directory grants for saved capabilities. Alternative permissions and effective access are not evaluated. No workload actions were run." }),
      rows.some((row) => row.status === "unknown") ? jsx("p", { children: "Unknown means the grant could not be verified, not that it is absent." }) : null,
      jsx("table", { style: { width: "100%", borderCollapse: "collapse" }, children: [
        jsx("thead", { children: jsx("tr", { children: ["Microsoft Graph permission", "Grant status", "Required by"].map((label) =>
          jsx("th", { scope: "col", style: cell, children: label }, label)) }) }),
        jsx("tbody", { children: rows.map((row) => jsx("tr", { children: [
          jsx("th", { scope: "row", style: cell, children: row.permission }),
          jsx("td", { style: cell, children: row.status === "unknown" ? GRAPH_CHECK_STATUS.unknown : jsx("span", {
            role: "img", "aria-label": GRAPH_CHECK_STATUS[row.status], title: GRAPH_CHECK_STATUS[row.status],
            style: { color: row.status === "granted" ? "var(--ui-success)" : "var(--destructive)", fontWeight: 700 },
            children: row.status === "granted" ? "✓" : "✕",
          }) }),
          jsx("td", { style: cell, children: row.operations.join(", ") }),
        ] }, row.permission)) }),
      ] }),
    ] }) : rows ? jsx("p", { role: "status", children: "No Graph permissions are declared for the saved capabilities in this mode." }) : null,
  ] });
}

const IDENTITY_FIELDS = [["tenant_id", "Tenant ID"], ["client_id", "Client ID"], ["user_id", "User ID"]];

function identityScope() {
  return JSON.stringify([host.state?.connectionId?.get?.(), host.state?.profile?.get?.()]);
}

function ScopedDashboard({ page, ctx }) {
  const [scope, setScope] = useState(identityScope());
  useEffect(() => {
    const refresh = () => setScope(identityScope());
    const stopConnection = host.state?.connectionId?.listen?.(refresh);
    const stopProfile = host.state?.profile?.listen?.(refresh);
    refresh();
    return () => { stopConnection?.(); stopProfile?.(); };
  }, []);
  return jsx(page, { ctx, scope }, scope);
}

function IdentityForm({ configuration, refreshPreflight, scope: pageScope = identityScope() }) {
  const [values, setValues] = useState({});
  const [message, setMessage] = useState("");
  const [saving, setSaving] = useState(false);
  const inFlight = useRef(false);
  const { current: scope } = useRef(pageScope);
  const profileLabel = JSON.parse(scope)[1] || "default";
  const submit = async (event) => {
    event.preventDefault();
    if (inFlight.current || identityScope() !== scope) return;
    const updates = Object.fromEntries(IDENTITY_FIELDS.flatMap(([key]) => {
      const value = values[key]?.trim();
      return value ? [[key, value]] : [];
    }));
    if (!Object.keys(updates).length) return;
    const profile = JSON.parse(scope)[1];
    inFlight.current = true;
    setSaving(true);
    setMessage("");
    try {
      const result = await host.request("plugins.manage", {
        action: "settings", key: "microsoft365", values: updates, ...(profile ? { profile } : {}),
      });
      if (identityScope() !== scope) return;
      if (!result?.ok || !Array.isArray(result.written) || !Object.keys(updates).every((key) => result.written.includes(key))) {
        throw new Error("Identity settings save not confirmed.");
      }
      setValues({});
      await Promise.all([configuration.refetch(), refreshPreflight?.()]);
      if (identityScope() === scope) setMessage("Identity settings saved.");
    } catch {
      if (identityScope() === scope) setMessage("Could not confirm the save. Check the current configuration before retrying.");
    } finally {
      inFlight.current = false;
      setSaving(false);
    }
  };

  return jsx("form", { onSubmit: submit, autoComplete: "off", children: [
    jsx(QueryMessage, { query: configuration, loading: "Loading configuration…", error: "Could not load configuration." }),
    jsx("p", { children: `Editing the active Hermes profile: ${profileLabel}. Leave a field blank to keep its current value.` }),
    ...IDENTITY_FIELDS.map(([key, label]) => jsx("label", { style: { display: "block", marginBottom: "12px" }, children: [
      jsx("span", { children: label }),
      jsx("input", { type: "text", value: values[key] ?? "", maxLength: 320, spellCheck: false, disabled: saving,
        placeholder: configuration.data?.[`${key}_configured`] ? "Configured (unchanged)" : "Not configured",
        style: { display: "block", width: "100%", maxWidth: "36rem", padding: "8px", color: "var(--ui-text-primary)", background: "transparent", border: "1px solid var(--ui-stroke-secondary)", borderRadius: "6px" },
        onChange: (event) => { const value = event.target.value; setValues((current) => ({ ...current, [key]: value })); setMessage(""); } }),
    ] }, key)),
    jsx(Button, { type: "submit", disabled: saving || !Object.values(values).some((value) => value.trim()), children: saving ? "Saving…" : "Save identity" }),
    message ? jsx("p", { role: "status", children: message }) : null,
    jsx("p", { children: ["Set or replace the client secret separately using the masked prompt from ", jsx("code", { children: "hermes plugins config microsoft365" }), "."] }),
  ] });
}

function IdentitySettingsPage({ ctx, scope = identityScope() }) {
  const configuration = useDashboardQuery(ctx, "/configuration", isConfigurationResponse, scope);
  return jsx(Section, { title: "Microsoft 365 identity", children: jsx(IdentityForm, { configuration, scope }, scope) });
}

function Microsoft365Page({ ctx, scope = identityScope() }) {
  const [draft, setDraft] = useState(INITIAL_DRAFT);
  const [loaded, setLoaded] = useState(false);
  const [configurationHydrated, setConfigurationHydrated] = useState(false);
  const [draftDirty, setDraftDirty] = useState(false);
  const [savingCapabilities, setSavingCapabilities] = useState(false);
  const [capabilitiesMessage, setCapabilitiesMessage] = useState("");
  const [reviewComplete, setReviewComplete] = useState(false);
  const currentStepButton = useRef(null);
  const lastStep = useRef(draft.step);
  const active = useRef(true);
  const saveInFlight = useRef(false);
  const key = storageName(scope);
  const configuration = useDashboardQuery(ctx, "/configuration", isConfigurationResponse, scope);
  const capabilities = useDashboardQuery(ctx, "/capabilities", isCapabilitiesResponse, scope);
  const preflight = useDashboardQuery(ctx, "/preflight", isPreflightResponse, scope);

  useEffect(() => {
    active.current = true;
    return () => { active.current = false; };
  }, []);

  useEffect(() => {
    let active = true;
    Promise.resolve(ctx.storage.get(key)).then((saved) => {
      if (active && isRecord(saved)) {
        setDraft((current) => ({ ...current, step: Math.max(0, Math.min(STEPS.length - 1, Number(saved.step) || 0)) }));
      }
      if (active) setLoaded(true);
    }).catch(() => { if (active) setLoaded(true); });
    return () => { active = false; };
  }, [ctx, key]);

  useEffect(() => {
    if (loaded) ctx.storage.set(key, { step: draft.step });
  }, [ctx, draft.step, key, loaded]);

  useEffect(() => {
    if (!loaded || configurationHydrated || !configuration.data || !capabilities.data
      || configuration.data.authentication_mode !== capabilities.data.authentication_mode) return;
    setDraft((current) => ({
      ...current,

      selected: selectedOperationsFromConfiguration(configuration.data.capabilities, capabilities.data.operations),
    }));
    setConfigurationHydrated(true);
  }, [capabilities.data, configuration.data, configurationHydrated, loaded]);

  const update = (patch) => setDraft((current) => ({ ...current, ...patch }));
  const goToStep = (step) => {
    setReviewComplete(false);
    update({ step });
  };
  useEffect(() => {
    if (lastStep.current !== draft.step) currentStepButton.current?.focus();
    lastStep.current = draft.step;
  }, [draft.step]);
  const toggleSelection = (id) => {
    setDraft((current) => ({ ...current, selected: boundedSelected(current.selected.includes(id)
      ? current.selected.filter((item) => item !== id)
      : [...current.selected, id]) }));
    setDraftDirty(true);
    setCapabilitiesMessage("");
  };
  const previous = () => goToStep(Math.max(0, draft.step - 1));
  const capabilityRows = capabilities.data ? capabilities.data.operations : [];
  const capabilityGroups = groupCapabilities(capabilityRows);
  const selectedCount = capabilityRows.filter((item) =>
    boundedSelected(draft.selected).includes(stableOperationId(item.service, item.operation))).length;
  const configuredMode = configuration.data && configuration.data.authentication_mode;
  const capabilityMode = capabilities.data && capabilities.data.authentication_mode;
  const canSaveCapabilities = configurationHydrated && Boolean(configuration.data && capabilities.data)
    && !configuration.isError && !capabilities.isError && configuredMode === capabilityMode;
  const preflightData = preflight.data;
  const progressionState = { capabilities, configuration, preflight };
  const canAdvance = canAdvanceFromStep(draft.step, progressionState);
  const onReview = draft.step === STEPS.length - 1;
  const onAuthorisation = draft.step === 3;
  const canContinue = onAuthorisation || (onReview ? canAdvanceFromStep(STEPS.length - 2, progressionState) : canAdvance);
  const blockedMessage = onAuthorisation ? "" : blockedStepMessage(Math.min(draft.step, STEPS.length - 2), progressionState);
  const next = () => {
    if (!canContinue) return;
    if (onReview) setReviewComplete(true);
    else goToStep(draft.step + 1);
  };

  const saveCapabilities = async () => {
    const currentScope = () => active.current && identityScope() === scope;
    if (saveInFlight.current || !currentScope()) return;
    if (!canSaveCapabilities) {
      setCapabilitiesMessage("Wait for the current configuration and capability list to load before saving.");
      return;
    }
    saveInFlight.current = true;
    setSavingCapabilities(true);
    setCapabilitiesMessage("");
    try {
      const profile = JSON.parse(scope)[1];
      const saved = await ctx.rest("/configuration/capabilities", {
        method: "PUT",
        ...(profile ? { profile } : {}),
        body: { capabilities: capabilitiesFromSelection(capabilityRows, draft.selected) },
      });
      if (!currentScope()) return;
      if (!isCapabilitiesSaveResponse(saved)) throw new Error("Invalid capability save response.");
      setDraft((current) => ({
        ...current,
        selected: selectedOperationsFromConfiguration(saved.capabilities, capabilityRows),
      }));
      setDraftDirty(false);
      setCapabilitiesMessage("Capabilities saved to the Microsoft 365 plugin settings.");
      await Promise.all([configuration.refetch(), preflight.refetch()]);
    } catch {
      if (currentScope()) setCapabilitiesMessage("Could not save capabilities. Check the selection and try again.");
    } finally {
      saveInFlight.current = false;
      if (currentScope()) setSavingCapabilities(false);
    }
  };

  return jsx("main", { style: { maxWidth: "940px", padding: "32px", margin: "0 auto" }, children: [
    jsx("header", { children: [
      jsx("div", { style: { display: "flex", alignItems: "center", gap: "10px" }, children: [
        jsx("h1", { style: { ...textStyle("26px"), margin: 0 }, children: "Connect Microsoft 365 to Hermes" }),
      ] }),
      jsx("p", { style: textStyle("14px", "var(--ui-text-secondary)"), children: "Local, secure setup for reviewing capabilities before any integration." }),
    ] }),
    jsx("nav", { "aria-label": "Configuration steps", style: { display: "flex", gap: "8px", marginTop: "28px", flexWrap: "wrap" }, children: STEPS.map((label, index) => jsx("button", {
      key: label, type: "button", disabled: index > draft.step, onClick: () => goToStep(index), "aria-current": index === draft.step ? "step" : undefined,
      ref: index === draft.step ? currentStepButton : undefined,
      style: { padding: "8px 10px", border: 0, borderBottom: `2px solid ${index === draft.step ? "var(--ui-accent)" : "var(--ui-stroke-secondary)"}`, background: "transparent", color: index === draft.step ? "var(--ui-text-primary)" : "var(--ui-text-secondary)" },
      children: `${index + 1}. ${label}`,
    })) }),
    draft.step === 0 ? jsx(Section, { title: "Overview", children: jsx("div", { style: { padding: "18px", border: "1px solid var(--ui-stroke-secondary)", borderRadius: "10px" }, children: [
      jsx("strong", { children: "First use" }),
      jsx("p", { style: textStyle("14px", "var(--ui-text-secondary)"), children: "Review the catalog and use Save capabilities to apply any changes." }),
      jsx(QueryMessage, { query: configuration, loading: "Loading configuration…", error: "Could not load configuration." }),
      configuredMode ? jsx(Badge, { children: `Configured mode: ${configuredMode}` }) : null,
    ] }) }) : null,
    draft.step === 1 ? jsx(Section, { title: "Entra conf", children: [
      jsx("p", { children: "Use application permissions only. No user sign-in is required." }),
      jsx("ol", { children: [
        jsx("li", { children: "In Microsoft Entra, go to App registrations and open or create the app for this plugin." }),
        jsx("li", { children: "Go to API permissions → Add a permission → Microsoft Graph → Application permissions. Add only the permissions listed for the capabilities you enabled in Features." }),
        jsx("li", { children: "Select Grant admin consent for your tenant and confirm that the required permissions show as granted." }),
        jsx("li", { children: "Enter the app details in Identity, then verify the grants in Authorisation Check." }),
      ] }),
    ] }) : null,
    draft.step === 2 ? jsx(Section, { title: "Identity", children: jsx(IdentityForm, { configuration, refreshPreflight: preflight.refetch, scope }, scope) }) : null,
    draft.step === 0 ? jsx(Section, { title: "Available capabilities", children: [
      jsx(QueryMessage, { query: capabilities, loading: "Loading capabilities…", error: "Could not load capabilities.", empty: "No capabilities were published by the dashboard." }),
      capabilityRows.length ? jsx("p", { role: "status", "aria-live": "polite", style: textStyle("13px", "var(--ui-text-secondary)"), children: `${selectedCount} operation(s) selected out of ${capabilityRows.length}. Operations unavailable in this authentication mode are visible but disabled. Selected writes still require host approval.` }) : null,
      capabilityGroups.length ? jsx("div", { style: { display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(230px, 1fr))", gap: "12px" }, children: capabilityGroups.map((group) => jsx("div", { key: group.service, style: { padding: "14px", border: "1px solid var(--ui-stroke-secondary)", borderRadius: "8px" }, children: [
        jsx("strong", { children: group.service }),
        jsx("ul", { style: { paddingLeft: "18px", marginBottom: 0 }, children: group.items.map((item) => jsx("li", { key: `${item.service}.${item.operation}`, style: textStyle("13px", "var(--ui-text-secondary)"), children: [
          `${item.operation}${item.write ? " (write; host approval required)" : ""} — ${item.status.reason}`,
          jsx(CapabilitySelection, { item, mode: capabilityMode, selected: boundedSelected(draft.selected), onToggle: toggleSelection }),
          jsx(CapabilityHelper, { item, mode: capabilityMode }),
        ] })) }),
      ] })) }) : null,
      jsx("div", { style: { marginTop: "16px" }, children: [
        jsx(Button, { onClick: saveCapabilities, disabled: savingCapabilities || !canSaveCapabilities, children: savingCapabilities ? "Saving…" : "Save capabilities" }),
        draftDirty ? jsx("p", { style: textStyle("12px", "var(--ui-text-secondary)"), children: "Unsaved capability changes" }) : null,
        capabilitiesMessage ? jsx("p", { role: "status", "aria-live": "polite", style: textStyle("13px", "var(--ui-text-secondary)"), children: capabilitiesMessage }) : null,
      ] }),
    ] }) : null,
    onAuthorisation ? jsx(Section, { title: "Authorisation Check", children: jsx(LocalGraphChecks, { ctx, scope }) }) : null,
    onReview ? jsx(Section, { title: "Review", children: [
      jsx("p", { children: "This review checks saved local settings only. It does not contact Microsoft or verify tenant access." }),
      jsx(QueryMessage, { query: preflight, loading: "Running preflight…", error: "Could not run preflight." }),
      preflightData ? jsx(PreflightDetails, { data: preflightData }) : null,
      draftDirty ? jsx("p", { children: "Capability edits are unsaved. Return to Features to save them." }) : null,
      reviewComplete && canContinue ? jsx("p", { role: "status", children: "Local review complete." }) : null,
    ] }) : null,
    blockedMessage ? jsx("p", { role: "alert", "aria-live": "polite", style: { ...textStyle("13px", "var(--ui-text-secondary)"), marginTop: "18px" }, children: blockedMessage }) : null,
    jsx("footer", { style: { display: "flex", justifyContent: "space-between", marginTop: "28px" }, children: [
      jsx(Button, { onClick: previous, disabled: draft.step === 0, children: "Previous" }),
      jsx(Button, { onClick: next, disabled: !canContinue || (onReview && reviewComplete), children: onReview ? "Complete local review" : "Continue" }),
    ] }),
  ] });
}

export default {
  id: "microsoft365",
  name: "Microsoft 365",
  defaultEnabled: false,
  register(ctx) {
    ctx.registerSettingsPage?.({ id: "identity", title: "Microsoft 365", icon: "cloud", render: () => jsx(ScopedDashboard, { page: IdentitySettingsPage, ctx }) });
    ctx.register({ id: "microsoft365-route", area: ROUTES_AREA, data: { path: "/microsoft365" }, render: () => jsx(ScopedDashboard, { page: Microsoft365Page, ctx }) });
    ctx.register({ id: "microsoft365-sidebar", area: SIDEBAR_NAV_AREA, data: { path: "/microsoft365", label: "Microsoft 365", codicon: "cloud" } });
    ctx.register({ id: "microsoft365-command", area: PALETTE_AREA, data: { label: "Configure Microsoft 365", keywords: ["Microsoft", "365", "configuration"] }, run: () => host.navigate("/microsoft365") });
  },
};
