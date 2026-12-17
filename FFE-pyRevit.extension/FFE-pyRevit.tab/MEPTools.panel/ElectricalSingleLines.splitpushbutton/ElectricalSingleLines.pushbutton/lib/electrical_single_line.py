# -*- coding: utf-8 -*-
"""Lay out electrical symbols with editable notes for manual drafting.

Key behaviors: reserve space for each pair and keep view names unique.
Revit 2025/2026: inputs are ElementId.Value keys and measured view feet.
Design: keep layout and saved family/type mappings independent of Revit.
"""
import math


def BuildEquipmentGrid(order, sizes, scale):
    """Return symbol and note centers in row order, with gaps in paper inches."""
    inch = scale / 12.0
    textGap, cellGap = 0.125 * inch, 0.5 * inch
    columns = int(math.ceil(math.sqrt(len(order))))
    widths = [0.0] * columns
    heights = {}
    for index, key in enumerate(order):
        row, column = divmod(index, columns)
        width, height, textWidth, textHeight = sizes[key]
        widths[column] = max(widths[column], width + textGap + textWidth)
        heights[row] = max(heights.get(row, 0.0), height, textHeight)

    symbols, notes = {}, {}
    y = 0.0
    for index, key in enumerate(order):
        row, column = divmod(index, columns)
        if column == 0:
            x = 0.0
            if row:
                y -= (heights[row - 1] + heights[row]) / 2.0 + cellGap
        width, _, textWidth, _ = sizes[key]
        symbols[key] = (x + width / 2.0, y)
        notes[key] = (x + width + textGap + textWidth / 2.0, y)
        x += widths[column] + cellGap
    return symbols, notes


def GetViewName(existingNames):
    """Keep previously arranged drawings intact on reruns."""
    base = u"Electrical Single-Line - Equipment"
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
