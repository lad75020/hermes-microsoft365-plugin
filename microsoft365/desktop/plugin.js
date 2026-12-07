import { Badge, Button, ROUTES_AREA, SIDEBAR_NAV_AREA, PALETTE_AREA, host, useQuery } from "@hermes/plugin-sdk";
import { useEffect, useRef, useState } from "react";
import { jsx } from "react/jsx-runtime";

const STORAGE_KEY = "microsoft365.desktop-draft";
const STEPS = ["Features", "Access mode", "Identity", "Local readiness", "Review"];
const INITIAL_DRAFT = { step: 0, mode: "application", selected: [] };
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

function useDashboardQuery(ctx, path, guard) {
  return useQuery({
    queryKey: ["microsoft365", path],
    queryFn: async () => {
      const payload = await ctx.rest(path, { method: "GET" });
      if (!guard(payload)) throw new Error("Invalid dashboard response.");
      return payload;
    },
    retry: false,
  });
}

function canAdvanceFromStep(step, { mode, capabilities, configuration, preflight }) {
  if (step === 0) {
    return !capabilities.isLoading
      && !capabilities.isError
      && capabilities.data
      && Array.isArray(capabilities.data.operations)
      && capabilities.data.operations.length > 0;
  }
  if (step === 1) return mode === "application";
  if (step === 2) return !configuration.isLoading && !configuration.isError && Boolean(configuration.data);
  if (step === 3) return !preflight.isLoading && !preflight.isError && Boolean(preflight.data) && preflight.data.locally_ready === true;
  return true;
}

function blockedStepMessage(step, { mode, capabilities, configuration, preflight }) {
  if (step === 0 && (capabilities.isLoading || capabilities.isError || !capabilities.data || capabilities.data.operations.length === 0)) {
    return "Cannot continue: wait for a valid, non-empty capabilities list.";
  }
  if (step === 1 && mode !== "application") return "Only Application mode is available in this version.";
  if (step === 2 && (configuration.isLoading || configuration.isError || !configuration.data)) {
    return "Cannot continue: configuration must load before proceeding.";
  }
  if (step === 3 && (preflight.isLoading || preflight.isError || !preflight.data || preflight.data.locally_ready !== true)) {
    return "Cannot continue: local preflight must be ready; this does not confirm remote access.";
  }
  return null;
}

function storageName() {
  const profile = host && host.state && host.state.profile;
  const value = profile && typeof profile.get === "function" ? profile.get() : "default";
  const safe = String(value || "default").replace(/[^a-zA-Z0-9._-]/g, "_");
  return `${STORAGE_KEY}.${safe}`;
}

function textStyle(size, color) {
  return { fontSize: size, color: color || "var(--ui-text-primary)" };
}

function Card({ title, description, disabled, selected, onClick, children }) {
  return jsx("button", {
    type: "button", disabled, onClick,
    style: {
      display: "block", width: "100%", textAlign: "left", padding: "16px", marginBottom: "12px",
      borderRadius: "10px", border: `1px solid ${selected ? "var(--ui-accent)" : "var(--ui-stroke-secondary)"}`,
      background: "var(--ui-background-secondary)", color: "var(--ui-text-primary)", opacity: disabled ? 0.55 : 1,
      cursor: disabled ? "not-allowed" : "pointer",
    },
    children: [
      jsx("div", { style: { display: "flex", justifyContent: "space-between", gap: "12px" }, children: [
        jsx("strong", { children: title }),
        disabled ? jsx(Badge, { children: "Not implemented yet" }) : null,
      ] }),
      jsx("p", { style: textStyle("13px", "var(--ui-text-secondary)"), children: description }),
      children,
    ],
  });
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

const GRAPH_CHECK_STATUS = {
  grant_found: "Grant found for all named registry permissions. Effective access is not verified.",
  grant_missing: "Grant missing for one or more named registry permissions. This does not prove inability to act.",
  grant_unknown: "Grant unknown: directory evidence was denied, invalid, unavailable, or incomplete.",
  unavailable: "Grant unknown: this diagnostic is unavailable for this mode or operation. Delegated credentials cannot safely request diagnostic scopes here.",
};

function LocalGraphChecks({ ctx, preflight, capabilities }) {
  const [picked, setPicked] = useState("");
  const [message, setMessage] = useState("");
  const [running, setRunning] = useState(false);
  const operations = Array.isArray(capabilities?.operations)
    ? Object.fromEntries(capabilities.operations.map((row) => [row.key || `${row.service}.${row.operation}`, { ...row, executable: row.status?.executable === true }]))
    : (isRecord(preflight.operation_status) ? preflight.operation_status : {});
  const keys = Object.keys(operations).sort();
  const eligible = keys.filter((key) => operations[key]?.executable === true);
  const selected = eligible.includes(picked) ? picked : eligible[0];

  const test = async () => {
    if (!selected || running) return;
    setRunning(true);
    setMessage("");
    const profile = host.state?.profile?.get?.();
    try {
      const result = await ctx.rest("/graph-access", {
        method: "POST", body: { operation: selected }, timeoutMs: 60000,
      });
      if (host.state?.profile?.get?.() !== profile) return;
      if (result?.operation !== selected || !Object.hasOwn(GRAPH_CHECK_STATUS, result.status)) {
        throw new Error("Invalid Graph access check response.");
      }
      setMessage(`${selected}: ${GRAPH_CHECK_STATUS[result.status]}`);
    } catch {
      if (host.state?.profile?.get?.() === profile) setMessage("Graph check unavailable. If the plugin was just updated, restart the backend and retry.");
    } finally {
      setRunning(false);
    }
  };

  return jsx("div", { children: [
    jsx("details", { open: true, children: [
      jsx("summary", { children: "Graph permissions for supported operations" }),
      jsx("p", { children: "These are the plugin’s declared permissions for the configured access mode, not a record of grants in Entra." }),
      keys.length ? jsx("ul", { style: { maxHeight: "14rem", overflowY: "auto" }, children: keys.map((key) => {
        const row = operations[key];
        const permissions = Array.isArray(row?.permissions) ? row.permissions.map((item) => safeText(item, "")).filter(Boolean) : [];
        return jsx("li", { children: `${safeText(key)}${row?.write ? " (write)" : ""}: ${permissions.join(", ") || "No Graph permission declared"}` }, key);
      }) }) : jsx("p", { children: "No supported operations to list." }),
    ] }),
    jsx("h3", { children: "Microsoft Graph directory grants" }),
    jsx("p", { children: "Checks named directory grants for supported operations, including disabled operations. Writes are not tested. No target access or effective authorization is verified; alternative grants are not evaluated." }),
    eligible.length ? jsx("label", { children: ["Operation to check ", jsx("select", {
      value: selected, disabled: running,
      onChange: (event) => { setPicked(event.target.value); setMessage(""); },
      children: eligible.map((key) => jsx("option", { value: key, children: key }, key)),
    })] }) : jsx("p", { children: "No supported operation is available to check." }),
    jsx(Button, { onClick: test, disabled: running || !selected, children: running ? "Checking…" : "Check directory grants" }),
    message ? jsx("p", { role: "status", children: message }) : null,
  ] });
}

function Microsoft365Page({ ctx }) {
  const [draft, setDraft] = useState(INITIAL_DRAFT);
  const [loaded, setLoaded] = useState(false);
  const [configurationHydrated, setConfigurationHydrated] = useState(false);
  const [draftDirty, setDraftDirty] = useState(false);
  const [savingCapabilities, setSavingCapabilities] = useState(false);
  const [capabilitiesMessage, setCapabilitiesMessage] = useState("");
  const [reviewComplete, setReviewComplete] = useState(false);
  const currentStepButton = useRef(null);
  const lastStep = useRef(draft.step);
  const key = storageName();
  const configuration = useDashboardQuery(ctx, "/configuration", isConfigurationResponse);
  const capabilities = useDashboardQuery(ctx, "/capabilities", isCapabilitiesResponse);
  const preflight = useDashboardQuery(ctx, "/preflight", isPreflightResponse);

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
    if (!loaded || configurationHydrated || !configuration.data || !capabilities.data) return;
    setDraft((current) => ({
      ...current,
      mode: configuration.data.authentication_mode,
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
  const preflightData = preflight.data;
  const progressionState = { mode: draft.mode, capabilities, configuration, preflight };
  const canAdvance = canAdvanceFromStep(draft.step, progressionState);
  const onReview = draft.step === STEPS.length - 1;
  const canContinue = onReview ? canAdvanceFromStep(STEPS.length - 2, progressionState) : canAdvance;
  const blockedMessage = blockedStepMessage(Math.min(draft.step, STEPS.length - 2), progressionState);
  const next = () => {
    if (!canContinue) return;
    if (onReview) setReviewComplete(true);
    else goToStep(draft.step + 1);
  };

  const saveCapabilities = async () => {
    if (!capabilities.data || !configurationHydrated) {
      setCapabilitiesMessage("Wait for the current configuration and capability list to load before saving.");
      return;
    }
    setSavingCapabilities(true);
    setCapabilitiesMessage("");
    try {
      const saved = await ctx.rest("/configuration/capabilities", {
        method: "PUT",
        body: { capabilities: capabilitiesFromSelection(capabilityRows, draft.selected) },
      });
      if (!isCapabilitiesSaveResponse(saved)) throw new Error("Invalid capability save response.");
      setDraft((current) => ({
        ...current,
        selected: selectedOperationsFromConfiguration(saved.capabilities, capabilityRows),
      }));
      setDraftDirty(false);
      setCapabilitiesMessage("Capabilities saved to the Microsoft 365 plugin settings.");
      await Promise.all([configuration.refetch(), preflight.refetch()]);
    } catch {
      setCapabilitiesMessage("Could not save capabilities. Check the selection and try again.");
    } finally {
      setSavingCapabilities(false);
    }
  };

  return jsx("main", { style: { maxWidth: "940px", padding: "32px", margin: "0 auto" }, children: [
    jsx("header", { children: [
      jsx("div", { style: { display: "flex", alignItems: "center", gap: "10px" }, children: [
        jsx("h1", { style: { ...textStyle("26px"), margin: 0 }, children: "Connect Microsoft 365 to Hermes" }),
        jsx(Badge, { children: "Alpha" }),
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
    draft.step === 1 ? jsx(Section, { title: "Access mode", children: [
      jsx(Card, { title: "Managed application (Application)", description: "The application acts according to configuration managed by your tenant.", selected: draft.mode === "application", onClick: () => update({ mode: "application" }), children: jsx("span", { style: textStyle("12px", "var(--ui-text-tertiary)"), children: "Available for local review" }) }),
      jsx(Card, { title: "Microsoft account (Delegated)", description: "Hermes would act on behalf of the signed-in person, respecting their own access.", disabled: true, selected: false, children: jsx("span", { style: textStyle("12px", "var(--ui-text-tertiary)"), children: "Unavailable in this initial version" }) }),
    ] }) : null,
    draft.step === 2 ? jsx(Section, { title: "Identity", children: [
      jsx(QueryMessage, { query: configuration, loading: "Loading configuration…", error: "Could not load configuration." }),
      configuration.data ? jsx("ul", { children: [
        jsx("li", { children: `Tenant ID: ${configuration.data.tenant_id_configured ? "Configured" : "Not configured"}` }),
        jsx("li", { children: `Client ID: ${configuration.data.client_id_configured ? "Configured" : "Not configured"}` }),
        jsx("li", { children: `User ID: ${configuration.data.user_id_configured ? "Configured" : "Not configured"}` }),
      ] }) : null,
      jsx("p", { children: "Manage identity settings in Settings → Plugins → Microsoft 365." }),
    ] }) : null,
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
        jsx(Button, { onClick: saveCapabilities, disabled: savingCapabilities || !configurationHydrated || !capabilities.data, children: savingCapabilities ? "Saving…" : "Save capabilities" }),
        draftDirty ? jsx("p", { style: textStyle("12px", "var(--ui-text-secondary)"), children: "Unsaved capability changes" }) : null,
        capabilitiesMessage ? jsx("p", { role: "status", "aria-live": "polite", style: textStyle("13px", "var(--ui-text-secondary)"), children: capabilitiesMessage }) : null,
      ] }),
    ] }) : null,
    draft.step === 3 ? jsx(Section, { title: "Local readiness", children: jsx("div", { style: { padding: "16px", border: "1px solid var(--ui-stroke-secondary)", borderRadius: "10px" }, children: [
      jsx("strong", { children: "Local environment" }),
      jsx("p", { style: textStyle("13px", "var(--ui-text-secondary)"), children: "This check does not contact Microsoft or verify a tenant." }),
      jsx(QueryMessage, { query: preflight, loading: "Running preflight…", error: "Could not run preflight." }),
      preflightData ? jsx("div", { children: [
        jsx("p", { style: textStyle("13px", "var(--ui-text-secondary)"), children: preflightData.locally_ready ? "Ready for local review." : "Local review is blocked until the dashboard-reported requirements are resolved." }),
        jsx(Badge, { children: `Remote status reported by the dashboard (not verified here): ${preflightData.remote_verification}` }),
        jsx(PreflightDetails, { data: preflightData }),
        jsx(LocalGraphChecks, { ctx, preflight: preflightData, capabilities: capabilities.data }),
      ] }) : null,
    ] }) }) : null,
    onReview ? jsx(Section, { title: "Review", children: [
      jsx("p", { children: "This review checks saved local settings only. It does not contact Microsoft or verify tenant access." }),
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
    ctx.register({ id: "microsoft365-route", area: ROUTES_AREA, data: { path: "/microsoft365" }, render: () => jsx(Microsoft365Page, { ctx }) });
    ctx.register({ id: "microsoft365-sidebar", area: SIDEBAR_NAV_AREA, data: { path: "/microsoft365", label: "Microsoft 365", codicon: "cloud" } });
    ctx.register({ id: "microsoft365-command", area: PALETTE_AREA, data: { label: "Configure Microsoft 365", keywords: ["Microsoft", "365", "configuration"] }, run: () => host.navigate("/microsoft365") });
  },
};
