"""Pure display layout tests; no native windows or Office processes are opened."""

import unittest

from multippt import screens
from multippt.models import PlaybackError


DISPLAYS = [
    {"id": "primary", "bounds": (0, 0, 1200, 800), "workArea": (0, 0, 1200, 760), "primary": True},
    {"id": "left", "bounds": (-1600, 0, 0, 900), "workArea": (-1600, 20, 0, 900), "primary": False},
]


class DisplayLayoutTests(unittest.TestCase):
    def test_only_explicit_bindings_are_resolved_and_same_display_is_allowed(self):
        channels = {"A": {}, "B": {"displayId": "left"}, "C": {"displayId": "left"}}
        bindings = screens.resolve_display_bindings(channels, DISPLAYS)
        self.assertEqual(set(bindings), {"B", "C"})
        self.assertIs(bindings["B"], DISPLAYS[1])
        self.assertIs(bindings["C"], DISPLAYS[1])

    def test_missing_explicit_display_is_an_error_even_with_primary_available(self):
        with self.assertRaisesRegex(PlaybackError, "configured display 'missing' is missing"):
            screens.resolve_display_bindings({"A": {"displayId": "missing"}}, DISPLAYS)

    def test_unbound_channels_do_not_invent_a_display_binding(self):
        self.assertEqual(screens.resolve_display_bindings({"A": {}}, []), {})

    def test_native_display_is_selected_by_largest_overlap_not_primary(self):
        self.assertEqual(screens.display_for_bounds((-1000, 100, 100, 700), DISPLAYS)["id"], "left")
        self.assertEqual(screens.display_for_bounds((-100, 100, 700, 700), DISPLAYS)["id"], "primary")

    def test_offscreen_or_missing_displays_never_fall_back_to_primary(self):
        for bounds, displays in (((1300, 0, 1800, 600), DISPLAYS), ((0, 0, 800, 600), [])):
            with self.subTest(bounds=bounds, displays=displays):
                with self.assertRaisesRegex(PlaybackError, "does not overlap"):
                    screens.display_for_bounds(bounds, displays)

    def test_move_preserves_window_size_and_uses_target_work_area(self):
        self.assertEqual(screens.move_bounds_to_display((10, 30, 810, 630), DISPLAYS[1]),
                         (-1600, 20, -800, 620))
        # An oversized window remains oversized; moving is not permission to resize it.
        self.assertEqual(screens.move_bounds_to_display((0, 0, 2000, 1000), DISPLAYS[1]),
                         (-1600, 20, 400, 1020))

    def test_window_already_inside_target_work_area_is_left_unchanged(self):
        bounds = (-1500, 50, -700, 650)
        self.assertEqual(screens.move_bounds_to_display(bounds, DISPLAYS[1]), bounds)

    def test_rehearsal_groups_tile_separately_inside_each_work_area(self):
        result = screens.tiled_placements({"primary": ["A", "B"], "left": ["C"]}, DISPLAYS)
        self.assertEqual(result["C"], DISPLAYS[1]["workArea"])
        self.assertEqual(set(result), {"A", "B", "C"})
        self.assertLessEqual(result["A"][2], result["B"][0])
        for channel in ("A", "B"):
            left, top, right, bottom = result[channel]
            self.assertTrue(0 <= left < right <= 1200)
            self.assertTrue(0 <= top < bottom <= 760)

    def test_rehearsal_missing_display_is_not_reassigned_and_tiny_tiles_are_rejected(self):
        with self.assertRaisesRegex(PlaybackError, "missing"):
            screens.tiled_placements({"missing": ["A"]}, DISPLAYS)
        with self.assertRaisesRegex(PlaybackError, "Too many channels"):
            screens.tiled_placements({"primary": list(range(100))}, DISPLAYS)

    def test_empty_groups_need_no_layout_and_duplicate_channel_is_rejected(self):
        self.assertEqual(screens.tiled_placements({}, []), {})
        with self.assertRaisesRegex(PlaybackError, "multiple rehearsal tiles"):
            screens.tiled_placements({"primary": ["A"], "left": ["A"]}, DISPLAYS)


if __name__ == "__main__":
    unittest.main()
