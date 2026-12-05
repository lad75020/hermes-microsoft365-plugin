import importlib.util
import json
from pathlib import Path
import sys


def test_manifest_api_loads_as_top_level_module(monkeypatch):
    dashboard = Path(__file__).resolve().parents[1] / "microsoft365" / "dashboard"
    manifest = json.loads((dashboard / "manifest.json").read_text(encoding="utf-8"))
    api_path = dashboard / manifest["api"]
    module_name = "hermes_dashboard_plugin_microsoft365"

    monkeypatch.setitem(sys.modules, module_name, None)
    try:
        from hermes_cli.plugin_isolation import import_user_code
    except ImportError:
        spec = importlib.util.spec_from_file_location(module_name, api_path)
        assert spec is not None and spec.loader is not None
        module = importlib.util.module_from_spec(spec)
        sys.modules[module_name] = module
        spec.loader.exec_module(module)
    else:
        module = import_user_code(api_path, module_name)

    assert module is not None
    assert module.router is not None
    assert {route.path for route in module.router.routes} == {"/configuration", "/capabilities", "/preflight"}
