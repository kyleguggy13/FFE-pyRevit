# -*- coding: utf-8 -*-
"""Purpose: read each Space's boundary so Loadwise can tell splits and combines apart.
Behaviors: finish-face boundary loops as XY points in feet, largest loop first, bounded.
Revit API: 2025/2026; ReadOutline runs in an API context. OutlineFromLoops is pure.
Design: Loadwise compares outlines between syncs by overlap, so a few hundredths of a
foot and the order of points do not matter; arcs are tessellated into points.
"""

MAX_LOOPS, MAX_LOOP_POINTS, MAX_POINTS = 50, 2000, 5000


def _area(points):
    total = 0.0
    for index in range(len(points)):
        x0, y0 = points[index - 1]
        x1, y1 = points[index]
        total += (x0 + x1) * (y1 - y0)
    return abs(total) / 2.0


def _clean(points):
    """Round to 0.01 ft and drop repeated points, including a closing copy of the first."""
    out = []
    for x, y in points:
        point = [round(float(x), 2) + 0.0, round(float(y), 2) + 0.0]
        if point[0] != point[0] or point[1] != point[1] or abs(point[0]) > 1e7 or abs(point[1]) > 1e7:
            raise ValueError("Boundary point out of range")
        if not out or out[-1] != point:
            out.append(point)
    if len(out) > 1 and out[0] == out[-1]:
        out.pop()
    if len(out) > MAX_LOOP_POINTS:
        step = len(out) / float(MAX_LOOP_POINTS)
        out = [out[int(index * step)] for index in range(MAX_LOOP_POINTS)]
    return out


def OutlineFromLoops(loops):
    """[[(x, y), ...], ...] -> {"loops": [[[x, y], ...], ...]} with the largest loop (the outer one) first, or None.

    Loops that enclose no area are dropped, then the smallest loops until the outline fits Loadwise's limits."""
    cleaned = []
    for points in loops:
        loop = _clean(points)
        if len(loop) >= 3 and _area(loop) > 0:
            cleaned.append(loop)
    cleaned.sort(key=_area, reverse=True)
    cleaned = cleaned[:MAX_LOOPS]
    while cleaned and sum(len(loop) for loop in cleaned) > MAX_POINTS:
        cleaned.pop()
    return {"loops": cleaned} if cleaned else None


def ReadOutline(space, db):
    """The Space's boundary at the finish faces, or None when it is unplaced or not enclosed."""
    if getattr(space, "Location", None) is None or not (getattr(space, "Area", 0) or 0) > 0:
        return None
    options = db.SpatialElementBoundaryOptions()
    options.SpatialElementBoundaryLocation = db.SpatialElementBoundaryLocation.Finish
    segments = space.GetBoundarySegments(options)
    loops = []
    for loop in segments or []:
        points = []
        for segment in loop:
            for point in segment.GetCurve().Tessellate():
                points.append((point.X, point.Y))
        loops.append(points)
    return OutlineFromLoops(loops)
