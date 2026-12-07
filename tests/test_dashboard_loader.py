import importlib.util
import json
from pathlib import Path
import subprocess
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
    assert {route.path for route in module.router.routes} == {
        "/configuration", "/configuration/capabilities", "/capabilities", "/preflight", "/graph-access"
    }


def test_dashboard_loads_without_plugin_parent_on_sys_path(tmp_path):
    root = Path(__file__).resolve().parents[1]
    api_path = root / "microsoft365" / "dashboard" / "plugin_api.py"
    script = """
import importlib.util
import sys
from pathlib import Path
from fastapi.testclient import TestClient

path = Path(sys.argv[1])
sys.path[:] = [entry for entry in sys.path if Path(entry).resolve() != path.parents[2]]
assert importlib.util.find_spec('microsoft365') is None
name = 'hermes_dashboard_plugin_microsoft365'
spec = importlib.util.spec_from_file_location(name, path)
module = importlib.util.module_from_spec(spec)
sys.modules[name] = module
spec.loader.exec_module(module)
assert str(path.parents[2]) not in sys.path
assert 'microsoft365' not in sys.modules
module.load_config = lambda: {}
client = TestClient(module.create_app())
assert client.get('/configuration').json()['capabilities'] == {}
assert client.get('/capabilities').json()['operations']
assert 'capabilities' in client.get('/preflight').json()['missing']
"""
    result = subprocess.run(
        [sys.executable, "-I", "-c", script, str(api_path)],
        cwd=tmp_path, capture_output=True, text=True, timeout=30,
    )
    assert result.returncode == 0, result.stderr
