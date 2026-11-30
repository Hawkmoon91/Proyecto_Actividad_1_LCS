"""Pruebas con oraculo independiente de fuerza bruta."""
from itertools import product
import random
import unittest

from lcs import ALGORITHMS, CpuLimit, is_subsequence


def brute_length(x: str, y: str) -> int:
    """Enumera subconjuntos de posiciones, sin usar la recurrencia de LCS."""
    if len(x) > len(y):
        x, y = y, x
    best = 0
    for mask in range(1 << len(x)):
        value = "".join(c for i, c in enumerate(x) if mask & (1 << i))
        if len(value) > best and is_subsequence(value, y):
            best = len(value)
    return best


class LcsTests(unittest.TestCase):
    def check_pair(self, x, y, expected):
        for label, algorithm in ALGORITHMS.items():
            with self.subTest(version=label, x=x[:30], y=y[:30]):
                value = algorithm(x, y)
                self.assertEqual(len(value), expected)
                self.assertTrue(is_subsequence(value, x))
                self.assertTrue(is_subsequence(value, y))

    def test_exhaustive_binary(self):
        strings = ["".join(p) for size in range(5)
                   for p in product("AB", repeat=size)]
        for x in strings:
            for y in strings:
                self.check_pair(x, y, brute_length(x, y))

    def test_random_small(self):
        rng = random.Random(1729)
        for _ in range(100):
            x = "".join(rng.choices("ACGT", k=rng.randrange(9)))
            y = "".join(rng.choices("ACGT", k=rng.randrange(9)))
            self.check_pair(x, y, brute_length(x, y))

    def test_known_cases(self):
        cases = [("", "XYZ", 0), ("ABC", "DEF", 0),
                 ("ABCBDAB", "BDCABA", 4), ("AAAA", "AA", 2),
                 ("ñá😊Z", "á😊X", 2), ("ABC", "ABC", 3)]
        for x, y, length in cases:
            self.check_pair(x, y, length)

    def test_large_identical(self):
        value = "ACGT" * 250
        self.check_pair(value, value, len(value))

    def test_unbalanced_and_nonunique(self):
        for x, y in [("AB" * 500, "AB"), ("AB", "AB" * 500),
                     ("AB" * 100, "BA" * 100)]:
            a, b = ALGORITHMS["B"](x, y), ALGORITHMS["C"](x, y)
            self.assertEqual(len(a), len(b))
            self.assertTrue(is_subsequence(a, x) and is_subsequence(a, y))

    def test_cpu_cutoff_is_not_a_solution(self):
        with self.assertRaises(CpuLimit):
            ALGORITHMS["A"]("A" * 20, "B" * 20, cpu_limit=1e-9)


if __name__ == "__main__":
    unittest.main(verbosity=2)
