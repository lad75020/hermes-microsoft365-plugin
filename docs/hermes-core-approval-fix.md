# Hermes Write Approval Boundary

The plugin contributes a `pre_tool_call` hook. For a selected, executable and valid write it returns an explicit approval directive naming the action. Invalid calls are refused before credential creation. At dispatch, the plugin rechecks the final arguments using the same operation contract. This guards validation but is not a substitute for the host verifying its own approval decision.

## Before enabling writes

1. Use a reviewed Hermes build and a user-facing approval path. Confirm that the host displays the intended operation, resource and fields, and binds approval to the final invocation.
2. Do not rely on an approval for an earlier payload when a hook or workflow subsequently changes the operation, target, or values. Require a fresh decision for changed arguments.
3. Keep the profile read-only if the host cannot establish this property. Do not deploy a historical core patch based solely on a plugin version or a passing offline test. This guide supplies no core patch.

`tests/test_wp12_adversarial.py` records the plugin's side of the contract; passing it does not prove every Hermes build's ordering or binding. Report host-side defects privately using the [security policy](../SECURITY.md).
