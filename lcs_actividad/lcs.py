"""Tres algoritmos de subsecuencia comun mas larga, sin dependencias externas.

Cada funcion devuelve una LCS, no solamente su longitud. Los empates pueden
producir secuencias diferentes con la misma longitud optima.
"""

from array import array
import sys
import time


class CpuLimit(Exception):
    """Interrupcion experimental; nunca representa una solucion de LCS."""


def recursive_lcs(x: str, y: str, cpu_limit: float | None = None) -> str:
    """Version A: recursion directa sin cache, poda ni memorizacion.

    Se usan indices para evitar copias de subcadenas. El camino actual y el
    mejor camino completo permiten reconstruir la LCS con memoria lineal.
    El contador solo sirve para comprobar el presupuesto cada 4096 llamadas.
    """
    m, n = len(x), len(y)
    sys.setrecursionlimit(max(sys.getrecursionlimit(), 2 * (m + n) + 200))
    path: list[str] = []
    best: list[str] = []
    calls = 0
    deadline = None if cpu_limit is None else time.process_time() + cpu_limit

    def visit(i: int, j: int) -> int:
        nonlocal best, calls
        calls += 1
        if deadline is not None and calls % 4096 == 0:
            if time.process_time() >= deadline:
                raise CpuLimit
        if i == m or j == n:
            if len(path) > len(best):
                best = path.copy()
            return 0
        if x[i] == y[j]:
            path.append(x[i])
            length = 1 + visit(i + 1, j + 1)
            path.pop()
            return length
        a = visit(i + 1, j)
        b = visit(i, j + 1)
        return a if a >= b else b

    optimum = visit(0, 0)
    assert len(best) == optimum
    return "".join(best)


def _last_row(x: str, xa: int, xb: int, y: str, ya: int, yb: int,
              reverse: bool = False) -> array:
    """Longitudes de LCS de un intervalo de x frente a prefijos de y.

    Una sola fila y una variable diagonal sustituyen la matriz completa.
    reverse recorre ambos intervalos al reves sin crear copias.
    """
    width = yb - ya
    row = array("I", [0]) * (width + 1)
    positions = range(xb - 1, xa - 1, -1) if reverse else range(xa, xb)
    for i in positions:
        diagonal = 0
        for j in range(1, width + 1):
            above = row[j]
            char = y[yb - j] if reverse else y[ya + j - 1]
            if x[i] == char:
                row[j] = diagonal + 1
            elif row[j - 1] > above:
                row[j] = row[j - 1]
            diagonal = above
    return row


def hirschberg_lcs(x: str, y: str) -> str:
    """Version B: divide y conquista de Hirschberg, con filas dinamicas.

    La cadena mas corta ocupa las columnas. Las filas se liberan ANTES de
    bajar a los hijos. La salida se acumula sin concatenaciones recursivas.
    Espacio auxiliar: O(min(m,n) + log(max(m,n)) + L), incluida la salida.
    """
    if len(x) < len(y):
        x, y = y, x
    result: list[str] = []

    def solve(xa: int, xb: int, ya: int, yb: int) -> None:
        height, width = xb - xa, yb - ya
        if height == 0 or width == 0:
            return
        if height == 1:
            if any(x[xa] == y[j] for j in range(ya, yb)):
                result.append(x[xa])
            return
        if width == 1:
            if any(y[ya] == x[i] for i in range(xa, xb)):
                result.append(y[ya])
            return
        middle = (xa + xb) // 2
        left = _last_row(x, xa, middle, y, ya, yb)
        right = _last_row(x, middle, xb, y, ya, yb, reverse=True)
        split, score = 0, -1
        for k in range(width + 1):
            candidate = left[k] + right[width - k]
            if candidate > score:  # Primer maximo: desempate determinista.
                split, score = k, candidate
        del left, right
        solve(xa, middle, ya, ya + split)
        solve(middle, xb, ya + split, yb)

    solve(0, len(x), 0, len(y))
    return "".join(result)


def tabular_lcs(x: str, y: str) -> str:
    """Version C: tabla completa bottom-up y reconstruccion hacia atras.

    array('I') guarda enteros sin signo, en vez de objetos Python por celda.
    La implementacion requiere min(m,n) <= 2**(8*itemsize)-1.
    """
    m, n = len(x), len(y)
    bits = 8 * array("I").itemsize
    if min(m, n) >= 2 ** bits:
        raise ValueError("La longitud excede la capacidad del tipo de celda")
    table = [array("I", [0]) * (n + 1) for _ in range(m + 1)]
    for i in range(1, m + 1):
        previous, current = table[i - 1], table[i]
        for j in range(1, n + 1):
            if x[i - 1] == y[j - 1]:
                current[j] = previous[j - 1] + 1
            else:
                a, b = previous[j], current[j - 1]
                current[j] = a if a >= b else b
    i, j = m, n
    result: list[str] = []
    while i and j:
        if x[i - 1] == y[j - 1]:
            result.append(x[i - 1])
            i, j = i - 1, j - 1
        elif table[i - 1][j] >= table[i][j - 1]:
            i -= 1
        else:
            j -= 1
    return "".join(reversed(result))


ALGORITHMS = {"A": recursive_lcs, "B": hirschberg_lcs, "C": tabular_lcs}


def is_subsequence(candidate: str, text: str) -> bool:
    position = 0
    for char in text:
        if position < len(candidate) and candidate[position] == char:
            position += 1
    return position == len(candidate)
