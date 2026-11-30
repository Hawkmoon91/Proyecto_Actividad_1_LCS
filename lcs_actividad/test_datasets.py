"""Comprueba los tamanos y la variedad de parejas de los experimentos."""
from collections import defaultdict
import unittest

from benchmark import generate_cases, SMALL_SIZES, SIZES, CONTROL_SIZES, PAIRS_PER_SIZE


class DatasetTests(unittest.TestCase):
    def test_sizes_distinct_pairs_and_reproducibility(self):
        cases = generate_cases()
        self.assertEqual(cases, generate_cases())
        self.assertEqual(len(cases), 51)
        self.assertEqual(len({c["id"] for c in cases}), len(cases))
        groups = defaultdict(list)
        for case in cases:
            groups[(case["family"], case["n"])].append(case)
            self.assertEqual(len(case["x"]), case["n"])
            self.assertEqual(len(case["y"]), case["n"])
            if case["family"] == "identical":
                self.assertEqual(case["x"], case["y"])
        for group in groups.values():
            self.assertEqual(len(group), PAIRS_PER_SIZE)
            self.assertEqual(len({(c["x"], c["y"]) for c in group}), PAIRS_PER_SIZE)
        for family, sizes in [("small", SMALL_SIZES), ("random", SIZES),
                              ("identical", CONTROL_SIZES)]:
            self.assertEqual(sorted(n for f, n in groups if f == family), sizes)


if __name__ == "__main__":
    unittest.main(verbosity=2)
