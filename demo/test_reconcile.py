import csv
import io
import unittest
from reconcile import HERE, example, read_accounts, reconcile


class Reconciliation(unittest.TestCase):
    def test_expected_rows(self):
        with (HERE / "expected.csv").open(encoding="utf-8", newline="") as data:
            self.assertEqual(list(csv.reader(data)), [list(map(str, r)) for r in example()])

    def test_conservation(self):
        rows = list(example())[1:]
        self.assertEqual(sum(r[3] for r in rows), -11289)
        self.assertEqual(len({r[0] for r in rows}), 9)

    def test_normalized_duplicate(self):
        with self.assertRaises(ValueError):
            read_accounts(io.StringIO("account,amount\na 1,12\n'A1,15\n"))

    def test_invalid_inputs(self):
        for row in ["001,12.5", ",12", "001,", "001,1,2"]:
            with self.subTest(row=row), self.assertRaises(ValueError):
                read_accounts(io.StringIO("account,amount\n" + row))

    def test_threshold(self):
        for delta in (-101, -100, 100, 101):
            row = next(reconcile({"A": delta}, {"A": 0}))
            self.assertEqual(row[4] == "OK", abs(delta) <= 100)

    def test_negative_tolerance(self):
        with self.assertRaises(ValueError):
            list(reconcile({}, {}, -1))


if __name__ == "__main__":
    unittest.main()
