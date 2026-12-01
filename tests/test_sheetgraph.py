import pytest
import web.sheetgraph as mod

CASES = [
    ("shg_topo_commit", (1,)),
    ("shg_result_version", (1,)),
    ("shg_cycle_detect", (1,)),
    ("shg_region_undo", (1,)),
    ("shg_cell_merge", (1,)),
    ("shg_view_scope", (1,)),
    ("load_sheetgraph", (1,)),
    ("build_sheetgraph", (1,)),
    ("render_sheetgraph", (1,)),
    ("validate_sheetgraph", (1,)),
    ("metrics_sheetgraph", (1,)),
    ("audit_sheetgraph", (1,)),
    ("fallback_sheetgraph", (1,)),
    ("determinism_sheetgraph", (1,)),
    ("replay_sheetgraph", (1,)),
]

@pytest.mark.parametrize("fn_name,args", CASES)
def test_contract(fn_name, args):
    fn = getattr(mod, fn_name)
    assert fn(*args) is not None
