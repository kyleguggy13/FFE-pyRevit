# -*- coding: utf-8 -*-
"""Trace equipment and lay out a top-down electrical single-line.

Key behaviors: keep one path per device, reserve space for labels and route
each shared branch with a single horizontal line.
Revit 2025/2026: inputs are ElementId.Value keys and measured view feet.
Design: keep geometry independent of the Revit host and use iterative passes
so deeply nested equipment does not depend on the Python recursion limit.
"""
import re


def BuildElectricalHierarchy(source, getChildren):
    """Return breadth-first keys, children per key and rejected directed edges.

    The first (shortest) path wins. Sorting by element ID makes ties stable
    even when Revit returns its element sets in a different order.
    """
    order = [source]
    parents = {source: None}
    children = {}
    skipped = []
    for parent in order:
        children[parent] = []
        for child in sorted(getChildren(parent)):
            if child in parents:
                reason = "additional upstream connection"
                if parents[child] == parent:
                    reason = "duplicate connection"
                else:
                    ancestor = parent
                    while ancestor is not None:
                        if ancestor == child:
                            reason = "cycle"
                            break
                        ancestor = parents[ancestor]
                skipped.append((parent, child, reason))
                continue
            parents[child] = parent
            children[parent].append(child)
            order.append(child)
    return order, children, skipped


def BuildDiagramLayout(order, children, sizes, scale):
    """Return symbol centers, note centers and unique feeder segments in feet.

    Each size is (symbol width, symbol height, note width, note height).
    Bounds are relative to the symbol center, not the center of its label.
    """
    inch = scale / 12.0
    textGap, branchGap, rowGap = 0.125 * inch, 0.5 * inch, 0.75 * inch
    bounds, offsets = {}, {}
    # Pack complete subtrees first. Asymmetric bounds leave room for the
    # note on the right while keeping single-child feeders vertical.
    for key in reversed(order):
        width, height, textWidth, textHeight = sizes[key]
        left = -width / 2.0
        right = width / 2.0 + textGap + textWidth
        branch = children[key]
        if branch:
            cursor = 0.0
            for child in branch:
                childLeft, childRight = bounds[child]
                offsets[child] = cursor - childLeft
                cursor = offsets[child] + childRight + branchGap
            midpoint = (offsets[branch[0]] + offsets[branch[-1]]) / 2.0
            for child in branch:
                offsets[child] -= midpoint
            left = min(left, -midpoint)
            right = max(right, cursor - branchGap - midpoint)
        bounds[key] = left, right

    depths = {order[0]: 0}
    xs = {order[0]: 0.0}
    rowHalf = {}
    for key in order:
        depth = depths[key]
        rowHalf[depth] = max(rowHalf.get(depth, 0.0),
                             sizes[key][1] / 2.0, sizes[key][3] / 2.0)
        for child in children[key]:
            depths[child] = depth + 1
            xs[child] = xs[key] + offsets[child]

    ys = [0.0]
    for depth in range(1, len(rowHalf)):
        ys.append(ys[-1] - rowHalf[depth - 1] - rowGap - rowHalf[depth])

    symbols, notes, lines = {}, {}, []
    for key in order:
        width, height, textWidth, textHeight = sizes[key]
        depth = depths[key]
        x, y = xs[key], ys[depth]
        symbols[key] = (x, y)
        notes[key] = (x + width / 2.0 + textGap + textWidth / 2.0, y)
        branch = children[key]
        if not branch:
            continue
        start = (x, y - height / 2.0)
        if len(branch) > 1:
            busY = y - rowHalf[depth] - rowGap / 2.0
            lines.append((start, (x, busY)))
            lines.append(((xs[branch[0]], busY), (xs[branch[-1]], busY)))
        for child in branch:
            end = (xs[child], ys[depth + 1] + sizes[child][1] / 2.0)
            tap = start if len(branch) == 1 else (xs[child], busY)
            lines.append((tap, end))
    return symbols, notes, lines


def GetViewName(sourceName, existingNames):
    """Make a fresh Revit view name even when a previous diagram was edited."""
    clean = re.sub(r"[\\:{}\[\]|;<>?\x60~\x00-\x1f]", "-", sourceName).strip(" .-")
    base = u"Electrical Single-Line - " + (clean[:160] or u"Equipment")
    used = set(name.lower() for name in existingNames)
    candidate = base
    number = 2
    while candidate.lower() in used:
        candidate = u"{} ({})".format(base, number)
        number += 1
    return candidate


def ReadMappings(rows):
    """Decode name pairs without using project-specific IDs or name delimiters."""
    result = {}
    if isinstance(rows, (list, tuple)):
        for row in rows:
            if (isinstance(row, (list, tuple)) and len(row) == 4
                    and all(isinstance(value, (type(u""), str)) for value in row)):
                result[tuple(row[:2])] = tuple(row[2:])
    return result
