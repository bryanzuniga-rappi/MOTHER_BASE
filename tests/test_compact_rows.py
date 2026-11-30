"""Lossless record storage: ordering, aliasing, updates and serialization."""
import copy
import csv
import io
import pickle
import random
import sys
import unittest
from unittest.mock import patch
from modules.compact_rows import CompactRow, ReferencePool


class CompactRowsTests(unittest.TestCase):
    def test_150_plans_equal_dictionary_storage(self):
        from tests._streamlit_stub import install
        install()
        import modelo_abasto as engine
        from tests.test_venom_engine import make_catalogs
        for seed in range(150):
            rng = random.Random(seed)
            stock = {(source, sku): rng.randint(0, 30) for source in (444, 831) for sku in range(10, 30)}
            stock.update({(destination, sku): rng.randint(0, 5) for destination in (100, 200) for sku in range(10, 30)})
            stores = {value: {"city": "CDMX", "city_norm": "CDMX", "warehouse_name": str(value)}
                      for value in (444, 831, 100, 200)}
            cat = make_catalogs(stock_base=stock, stores=stores,
                store_capacity={100: rng.uniform(.01, 2), 200: rng.uniform(.01, 2)},
                swa_potential_gain={(s, p): rng.random() for s in (100, 200) for p in range(10, 30)})
            config = engine.Config(origin_warehouses=(444, 831), max_tasks=rng.randint(0, 30))
            rows = [dict(WAREHOUSE_DESTINATION=s, RETAIL_ID=p, INPUT_ROW=i + 2, SKU_NAME="",
                CURRENT_INVENTORY=stock[(s, p)], PREDICTED_DEMAND=rng.randint(0, 30),
                PREDICTED_OPENING_INVENTORY=rng.randint(0, 20), MOV_ORIGINAL=rng.randint(0, 20))
                for i, (s, p) in enumerate((s, p) for s in (100, 200) for p in range(10, 30))]
            actual = engine.plan_transfers(copy.deepcopy(rows), copy.deepcopy(cat), config)
            with patch.object(engine, "CompactRow", dict):
                expected = engine.plan_transfers(copy.deepcopy(rows), copy.deepcopy(cat), config)
            self.assertEqual([dict(row) for row in actual.base_rows], expected.base_rows)
            self.assertEqual(actual.allocation_rows, expected.allocation_rows)
            self.assertEqual(actual.capacity_rows, expected.capacity_rows)
            self.assertEqual(actual.tasks_used, expected.tasks_used)
            self.assertEqual(actual.warnings, expected.warnings)

    def test_wide_record_storage_is_smaller_without_losing_columns(self):
        expected = {f"column_{index}": index for index in range(100)}
        actual = CompactRow(expected)
        self.assertEqual(list(actual.items()), list(expected.items()))
        self.assertLess(sys.getsizeof(actual) + sys.getsizeof(actual._values), sys.getsizeof(expected) / 2)

    def test_dictionary_operations_and_order(self):
        expected = {"a": 1, "b": None}
        actual = CompactRow(expected)
        actual.update({"b": 3, "c": 4})
        expected.update({"b": 3, "c": 4})
        self.assertEqual(list(actual.items()), list(expected.items()))
        self.assertEqual(actual.pop("b"), expected.pop("b"))
        actual["b"] = expected["b"] = 5
        self.assertEqual(list(actual), list(expected))
        self.assertEqual(actual.setdefault("c", 99), 4)
        self.assertEqual(actual.get("absent", 19), 19)
        with self.assertRaises(KeyError):
            actual.pop("absent")
        self.assertEqual(actual.pop("absent", 20), 20)

    def test_layout_shared_but_values_independent(self):
        left = CompactRow({"a": [], "b": 2})
        right = left.copy()
        self.assertIs(left._layout, right._layout)
        self.assertIs(left["a"], right["a"])
        right["b"] = 8
        right["c"] = 10
        self.assertEqual(left["b"], 2)
        self.assertNotIn("c", left)
        self.assertEqual(list(right), ["a", "b", "c"])

    def test_growth_does_not_change_existing_rows(self):
        rows = [CompactRow({"id": index}) for index in range(200)]
        rows[0].update({f"col_{index}": index for index in range(100)})
        self.assertEqual(len(rows[-1]), 1)
        self.assertEqual(rows[-1]["id"], 199)

    def test_copy_pickle_and_csv(self):
        row = CompactRow({"a": None, "b": "Ñ, café", "c": [2]})
        self.assertEqual(dict(pickle.loads(pickle.dumps(row))), dict(row))
        deep = copy.deepcopy(row)
        self.assertIsNot(deep["c"], row["c"])
        def serialize(value):
            output = io.StringIO()
            writer = csv.DictWriter(output, fieldnames=list(value))
            writer.writeheader(); writer.writerow(value)
            return output.getvalue()
        self.assertEqual(serialize(row), serialize(dict(row)))

    def test_random_edits_equal_dict(self):
        rng = random.Random(20261130)
        actual = CompactRow(); expected = {}
        for _ in range(3000):
            key = rng.choice([None, *range(20)])
            operation = rng.randrange(5)
            if operation == 0:
                value = rng.randrange(1000)
                actual[key] = expected[key] = value
            elif operation == 1:
                self.assertEqual(actual.pop(key, None), expected.pop(key, None))
            elif operation == 2:
                self.assertEqual(actual.setdefault(key, -1), expected.setdefault(key, -1))
            elif operation == 3:
                self.assertEqual(actual.get(key), expected.get(key))
            else:
                self.assertEqual(dict(actual.copy()), expected)
            self.assertEqual(list(actual.items()), list(expected.items()))

    def test_pool_is_bounded_and_does_not_mutate_other_rows(self):
        pool = ReferencePool(limit=4)
        shared = pool.add(frozenset(), "input.csv")
        self.assertIs(shared, pool.add(frozenset(), "input.csv"))
        changed = pool.add(shared, "second.csv")
        self.assertEqual(shared, {"input.csv"})
        self.assertEqual(changed, {"input.csv", "second.csv"})
        for index in range(100):
            pool.add(frozenset(), str(index))
        self.assertLessEqual(len(pool._sets), 4)


if __name__ == "__main__":
    unittest.main()
