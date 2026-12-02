# -*- coding: utf-8 -*-
"""Purpose: verify Space boundary outlines sent to Loadwise for split/combine detection.
Behaviors: finish boundaries, tessellated arcs, rounding, outer loop first and limits.
Revit API: boundary segments and curves are faked; no Revit install is needed.
Design: OutlineFromLoops is pure; ReadOutline is checked through the fake API surface.
"""
import json
import pathlib
import sys
import unittest
from types import SimpleNamespace as NS

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / 'lib'))
from space_outlines import MAX_LOOP_POINTS, MAX_POINTS, OutlineFromLoops, ReadOutline


def segment(*points):
    return NS(GetCurve=lambda: NS(Tessellate=lambda: [NS(X=x, Y=y) for x, y in points]))


def square(x, y, size):
    return [segment((x, y), (x + size, y)), segment((x + size, y), (x + size, y + size)),
            segment((x + size, y + size), (x, y + size)), segment((x, y + size), (x, y))]


class OutlineTests(unittest.TestCase):
    def setUp(self):
        self.options = []
        def options():
            option = NS()
            self.options.append(option)
            return option
        self.db = NS(SpatialElementBoundaryOptions=options, SpatialElementBoundaryLocation=NS(Finish='finish'))

    def space(self, loops, placed=True, area=100):
        return NS(Location=object() if placed else None, Area=area, GetBoundarySegments=lambda options: loops)

    def test_finish_boundary_with_a_hole_puts_the_outer_loop_first(self):
        outline = ReadOutline(self.space([square(4, 4, 2), square(0, 0, 10)]), self.db)
        self.assertEqual('finish', self.options[0].SpatialElementBoundaryLocation)
        self.assertEqual({'loops': [[[0, 0], [10, 0], [10, 10], [0, 10]], [[4, 4], [6, 4], [6, 6], [4, 6]]]}, outline)
        json.dumps(outline, allow_nan=False)

    def test_arcs_are_tessellated_and_points_rounded_to_a_hundredth(self):
        arc = segment((10, 0), (10.7071234, 0.29289), (11, 1), (10.70711, 1.70711), (10, 2))
        outline = ReadOutline(self.space([[segment((0, 0), (10, 0)), arc, segment((10, 2), (0, 2)), segment((0, 2), (0, 0))]]), self.db)
        self.assertEqual([[0, 0], [10, 0], [10.71, 0.29], [11, 1], [10.71, 1.71], [10, 2], [0, 2]], outline['loops'][0])

    def test_unplaced_unenclosed_and_flat_spaces_have_no_outline(self):
        self.assertIsNone(ReadOutline(self.space([square(0, 0, 10)], placed=False), self.db))
        self.assertIsNone(ReadOutline(self.space([square(0, 0, 10)], area=0), self.db))
        self.assertIsNone(ReadOutline(self.space([]), self.db))
        self.assertIsNone(ReadOutline(self.space(None), self.db))
        self.assertIsNone(OutlineFromLoops([[(0, 0), (5, 0), (10, 0)]]), 'a loop with no area is dropped')

    def test_large_outlines_are_thinned_to_loadwise_limits(self):
        long_loop = [(i * 0.01, 0) for i in range(3000)] + [(30, 5), (0, 5)]
        outline = OutlineFromLoops([long_loop])
        self.assertEqual(MAX_LOOP_POINTS, len(outline['loops'][0]))
        loops = [[(x, 0), (x + 1, 0), (x + 1, 1)] + [(x + 0.5, 1 + i * 0.01) for i in range(1, 1000)] for x in range(0, 60, 2)]
        outline = OutlineFromLoops(loops)
        self.assertLessEqual(sum(len(loop) for loop in outline['loops']), MAX_POINTS)
        self.assertEqual(4, len(outline['loops']), 'loops are dropped until the rest fit')


if __name__ == '__main__':
    unittest.main()
