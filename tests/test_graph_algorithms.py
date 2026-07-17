from __future__ import annotations

from excel_application_wiki.lineage import _cycles
from excel_application_wiki.risk import _strongly_connected_components


def _chain(length: int) -> dict[str, set[str]]:
    graph = {f"node-{index:04d}": {f"node-{index + 1:04d}"} for index in range(length - 1)}
    graph[f"node-{length - 1:04d}"] = set()
    return graph


def _long_cycle_graph(length: int, cycle_start: int) -> dict[str, set[str]]:
    graph = _chain(length)
    graph[f"node-{length - 1:04d}"].add(f"node-{cycle_start:04d}")
    return graph


def test_risk_scc_handles_two_thousand_node_acyclic_chain() -> None:
    components = _strongly_connected_components(_chain(2_000))

    assert len(components) == 2_000
    assert all(len(component) == 1 for component in components)


def test_risk_scc_handles_long_graph_with_cycle() -> None:
    graph = _long_cycle_graph(2_500, 1_500)

    components = _strongly_connected_components(graph)
    cyclic_components = [component for component in components if len(component) > 1]

    assert len(cyclic_components) == 1
    assert set(cyclic_components[0]) == {f"node-{index:04d}" for index in range(1_500, 2_500)}


def test_lineage_cycles_handles_two_thousand_node_acyclic_chain() -> None:
    assert _cycles(_chain(2_000)) == []


def test_lineage_cycles_handles_long_graph_with_cycle() -> None:
    graph = _long_cycle_graph(2_500, 1_500)
    expected = sorted(f"node-{index:04d}" for index in range(1_500, 2_500))

    assert _cycles(graph) == [expected]
