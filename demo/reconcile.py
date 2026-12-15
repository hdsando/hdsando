"""Independent integer-XAF example for SAFA. Python 3.9+, standard library."""
import csv
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent


def read_accounts(stream):
    rows = csv.reader(stream, strict=True)
    if next(rows, None) != ["account", "amount"]:
        raise ValueError("Expected account,amount")
    accounts = {}
    for line, (raw, amount) in enumerate(rows, 2):
        key = raw.replace(" ", "").replace("'", "").upper()
        if not re.fullmatch(r"[A-Z0-9]+", key) or key in accounts:
            raise ValueError(f"Invalid or duplicate account on line {line}")
        if not re.fullmatch(r"-?[0-9]+", amount):
            raise ValueError(f"Expected integer XAF on line {line}")
        accounts[key] = int(amount)
    return accounts


def reconcile(gl, balance, tolerance=100):
    if tolerance < 0:
        raise ValueError("Negative tolerance")
    for key in sorted(gl.keys() | balance.keys()):
        left, right = gl.get(key, 0), balance.get(key, 0)
        delta = left - right
        if key not in gl:
            source, status = "Balance Only", "Présent Bal / Absent GL"
        elif key not in balance:
            source, status = "GL Only", "Présent GL / Absent Bal"
        else:
            source = "Match"
            status = "OK" if abs(delta) <= tolerance else "Ecart à analyser"
        if left == right == 0:
            status = "Sans mouvement"
        yield key, left, right, delta, status, source


def example():
    def load(name):
        with (HERE / name).open(encoding="utf-8-sig", newline="") as stream:
            return read_accounts(stream)
    yield ["account", "gl", "balance", "difference", "status", "source"]
    yield from reconcile(load("gl.csv"), load("balance.csv"))


if __name__ == "__main__":
    csv.writer(sys.stdout, lineterminator="\n").writerows(example())
