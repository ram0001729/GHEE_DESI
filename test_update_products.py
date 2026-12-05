import sys
import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import update_products


PRODUCT_HEADERS = [
    "Parent Product Name", "Child Product Name", "Sale Price", "MRP Price",
    "Stock", "Quantity", "Unit", "Category", "Sub-category", "Extra Field",
]
FARMER_HEADERS = [
    "Product name", "Product Category", "Delivered Qnty", "Unit", "Pack Size",
    "Count of Pack", "Sale Price", "MRP", "Farmer Note",
]


def write_workbook(path, sheet_name, headers, rows):
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = sheet_name
    worksheet.append(headers)
    for row in rows:
        worksheet.append(row)
    workbook.save(path)


class ProductUpdaterTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.product_path = self.root / "products.xlsx"
        self.farmer_path = self.root / "farmer.xlsx"
        self.output_path = self.root / "updated.xlsx"

    def tearDown(self):
        self.temp_dir.cleanup()

    def write_products(self, rows):
        write_workbook(self.product_path, "Products", PRODUCT_HEADERS, rows)

    def write_farmer(self, rows, headers=FARMER_HEADERS):
        write_workbook(self.farmer_path, "Extract", headers, rows)

    def run_update(self):
        update_products.main(
            self.product_path, self.farmer_path, self.output_path,
            product_sheet="Products", farmer_sheet="Extract",
        )
        return load_workbook(
            BytesIO(self.output_path.read_bytes()), data_only=True, read_only=True
        )

    def test_category_breaks_equal_name_and_pack_tie(self):
        self.write_products([
            ["Banana", "1 Piece", 10, 12, 4, 1, "Piece", "Vegetables", "", "veg row"],
            ["Banana", "1 Piece", 11, 13, 5, 1, "Piece", "Fruits", "", "fruit row"],
        ])
        self.write_farmer([
            ["Banana", "Fruit", 2, "Piece", 1, 2, 18, 20, "farmer"],
        ])

        workbook = self.run_update()
        products = workbook["Products"]
        self.assertEqual(products["E2"].value, 4)
        self.assertEqual(products["E3"].value, 7)
        self.assertEqual(products["C3"].value, 18)
        self.assertEqual(workbook["Manual Review"].max_row, 1)
        self.assertEqual(workbook["Update Log"].max_row, 2)
        workbook.close()

    def test_local_language_names_normalize_to_catalogue_names(self):
        cases = [
            ("पालक", "spinach"),
            ("ફુદીનો", "mint"),
            ("કાચું કેળું", "Raw Banana"),
            ("पीली शिमला मिर्च", "Yellow Capsicum"),
        ]
        for farmer_name, catalogue_name in cases:
            with self.subTest(farmer_name=farmer_name):
                self.assertEqual(
                    update_products.normalize(farmer_name),
                    update_products.normalize(catalogue_name),
                )

    def test_blank_delivered_quantity_keeps_existing_stock(self):
        self.write_products([
            ["Apple", "1 kg", 10, 12, 5, 1, "kg", "Fruits", "", "keep me"],
        ])
        self.write_farmer([
            ["Apple", "Fruits", None, "kg", 1, None, 11, 13, "blank delivery"],
        ])

        workbook = self.run_update()
        products = workbook["Products"]
        self.assertEqual(products["C2"].value, 11)
        self.assertEqual(products["D2"].value, 13)
        self.assertEqual(products["E2"].value, 5)
        log_rows = list(workbook["Update Log"].values)[1:]
        self.assertEqual(len(log_rows), 1)
        self.assertIn("not numeric", log_rows[0][-1])
        self.assertEqual(products["J2"].value, "keep me")
        workbook.close()

    def test_text_delivered_quantity_counts_zero_and_warns(self):
        self.write_products([
            ["Apple", "1 kg", 10, 12, 5, 1, "kg", "Fruits", "", "keep me"],
        ])
        self.write_farmer([
            ["Apple", "Fruits", "abc", "kg", 1, None, "abc", "not a price", "text delivery"],
        ])

        workbook = self.run_update()
        products = workbook["Products"]
        self.assertEqual(products["C2"].value, 10)
        self.assertEqual(products["D2"].value, 12)
        self.assertEqual(products["E2"].value, 5)
        warning = list(workbook["Update Log"].values)[1][-1]
        self.assertIn("Delivered quantity was not numeric", warning)
        self.assertIn("Sale Price was not numeric", warning)
        self.assertEqual(products["J2"].value, "keep me")
        workbook.close()

    def test_two_farmer_rows_add_stock_and_last_nonblank_prices_win(self):
        self.write_products([
            ["Tomato", "1 kg", 5, 7, 3, 1, "kg", "Vegetables", "", "unchanged"],
        ])
        self.write_farmer([
            ["Tomato", "Vegetables", 2, "kg", 1, 2, 8, 10, "first"],
            ["Tomato", "Vegetables", 3, "kg", 1, 3, 11, 14, "second"],
        ])

        workbook = self.run_update()
        products = workbook["Products"]
        self.assertEqual(products["E2"].value, 8)
        self.assertEqual(products["C2"].value, 11)
        self.assertEqual(products["D2"].value, 14)
        self.assertEqual(products["J2"].value, "unchanged")
        self.assertEqual(workbook["Update Log"].max_row, 3)
        workbook.close()

    def test_stock_mode_can_use_sku_units_or_literal_delivered_quantity(self):
        self.write_products([
            ["Yellow Capsicum", "250 gm", 10, 12, 0, 250, "gm", "Vegetables", "", "same"],
        ])
        self.write_farmer([
            ["Yellow Capsicum", "Vegetables", 2, "kg", 0.25, 8, 10, 12, "farmer"],
        ])

        workbook = self.run_update()
        self.assertEqual(workbook["Products"]["E2"].value, 8)
        workbook.close()

        with patch.object(update_products, "STOCK_UPDATE_MODE", "delivered_quantity"):
            workbook = self.run_update()
        self.assertEqual(workbook["Products"]["E2"].value, 2)
        workbook.close()

    def test_smaller_pack_fallback_is_opt_in_and_selects_closest_larger_sku(self):
        self.write_products([
            ["Rose Apple/Panneer", "500 gm", 40, 45, 1, 500, "gm", "Fruits", "", "small"],
            ["Rose Apple/Panneer", "1 kg", 70, 75, 10, 1, "kg", "Fruits", "", "large"],
        ])
        self.write_farmer([
            ["Rose Apple", "Fruits", 2, "kg", 0.25, 8, 45, 50, "farmer"],
        ])

        workbook = self.run_update()
        self.assertEqual(workbook["Manual Review"].max_row, 2)
        suggestion = workbook["Manual Review"]["K2"].value
        self.assertEqual(
            suggestion,
            "+4 on the 500 g SKU or +2 on the 1 kg SKU. No update has been applied.",
        )
        self.assertEqual(workbook["Products"]["E2"].value, 1)
        workbook.close()

        with patch.object(update_products, "ALLOW_PACK_MULTIPLE_MATCH", True):
            workbook = self.run_update()
        self.assertEqual(workbook["Update Log"].max_row, 2)
        self.assertEqual(workbook["Manual Review"].max_row, 1)
        self.assertEqual(workbook["Products"]["E2"].value, 5)
        self.assertEqual(workbook["Products"]["E3"].value, 10)
        workbook.close()

    def test_missing_required_column_has_actionable_error(self):
        self.write_products([
            ["Apple", "1 kg", 10, 12, 5, 1, "kg", "Fruits", "", "keep me"],
        ])
        headers = [header for header in FARMER_HEADERS if header != "Delivered Qnty"]
        self.write_farmer([], headers=headers)

        with self.assertRaisesRegex(ValueError, "Could not find column for 'delivered'"):
            self.run_update()


if __name__ == "__main__":
    unittest.main()