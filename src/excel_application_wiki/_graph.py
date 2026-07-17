from __future__ import annotations


def strongly_connected_components(graph: dict[str, set[str]]) -> list[list[str]]:
    """Return strongly connected components without using Python recursion.

    This is Tarjan's algorithm with an explicit DFS frame stack. Sorting roots
    and adjacency lists keeps traversal, and therefore component ordering,
    deterministic even when callers construct the graph with sets.
    """

    index = 0
    component_stack: list[str] = []
    on_component_stack: set[str] = set()
    indices: dict[str, int] = {}
    lowlink: dict[str, int] = {}
    components: list[list[str]] = []

    def begin(node: str, frames: list[tuple[str, list[str], int]]) -> None:
        nonlocal index
        indices[node] = index
        lowlink[node] = index
        index += 1
        component_stack.append(node)
        on_component_stack.add(node)
        frames.append((node, sorted(graph.get(node, set())), 0))

    for root in sorted(graph):
        if root in indices:
            continue

        frames: list[tuple[str, list[str], int]] = []
        begin(root, frames)
        while frames:
            node, targets, target_index = frames[-1]
            if target_index < len(targets):
                target = targets[target_index]
                frames[-1] = (node, targets, target_index + 1)
                if target not in indices:
                    begin(target, frames)
                elif target in on_component_stack:
                    lowlink[node] = min(lowlink[node], indices[target])
                continue

            frames.pop()
            if lowlink[node] == indices[node]:
                component: list[str] = []
                while component_stack:
                    item = component_stack.pop()
                    on_component_stack.remove(item)
                    component.append(item)
                    if item == node:
                        break
                components.append(component)

            if frames:
                parent = frames[-1][0]
                lowlink[parent] = min(lowlink[parent], lowlink[node])

    return components
