# Product workbook updater

## Approach

The script normalizes product names by lowercasing, removing punctuation, standardizing common units and spelling variants, and sorting tokens. Common Hindi and Gujarati produce names are mapped through `LOCAL_PHRASES`; add local names there as needed. It uses Python's `difflib` for name matching. When a catalogue parent has multiple variants, farmer pack size and unit are used to select the matching SKU. Approximate weight ranges in catalogue variant names are also considered. For close name matches, the farmer's Product Category is compared with the catalogue Category and Sub-category as a tie-breaker. Strong, unambiguous matches are updated automatically; conflicting pack sizes and lower-confidence matches go to **Manual Review**; weak matches and missing products go to **Unmatched**.

For each automatic match, Sale Price and MRP are overwritten only when the farmer value is present and numeric. Delivered Quantity is converted to the matched catalogue SKU's stock units using its pack size and unit; **Count of Pack** is used when the units cannot be converted. The raw delivered quantity, stock addition, and any conversion warning appear in **Update Log**. Blank or invalid quantities count as zero. Blank prices leave the catalogue values unchanged. The catalogue workbook is loaded and edited in place at the cell level, preserving its other sheets, fields, and formatting. The three generated report sheets are replaced each run. The original workbook is never overwritten.

## Tools

Python 3.9+ and `openpyxl`.

Install dependencies:

```bash
python -m pip install -r requirements.txt
```

## Run

```bash
python update_products.py "Product Details XL.xls" "Farmer Extract XL.xls" Updated_Product.xlsx
```

The script reads the active worksheet in each workbook by default. To choose another sheet:

```bash
python update_products.py product.xlsx farmer.xlsx Updated_Product.xlsx --product-sheet Products --farmer-sheet Extract
```

The first row must contain headers. Common aliases are configured at the top of `update_products.py`. XLSX-format files are supported even if their filename ends in `.xls`; older binary `.xls` files must first be saved as `.xlsx`.

Run the automated tests with Python's built-in `unittest`:

```bash
python -m unittest -v test_update_products
```

## Output and limitations

The output contains the updated catalogue and **Update Log**, **Manual Review**, and **Unmatched** sheets. Manual Review includes a **Suggested resolution** column when nearby catalogue pack sizes allow the delivered quantity to be expressed as candidate SKU counts; suggestions are informational and do not change stock. Check the latter two sheets before using the results. Adjust `AUTO_THRESHOLD`, `REVIEW_THRESHOLD`, `MARGIN`, `CATEGORY_TIE_MARGIN`, `SPELLING`, and `LOCAL_PHRASES` to suit the catalogue. If multiple farmer rows match one catalogue item, each row's stock is added and the last nonblank price encountered is retained. Products missing from the catalogue are reported, not invented or added to it. In the provided workbook, Rose Apple remains in manual review because its 250 g pack is not in the catalogue; four other extract products have no corresponding catalogue entries.

## Optional policies

- `STOCK_UPDATE_MODE = "sku_units"` is the default because catalogue stock is a count of sellable SKU packs, not bulk weight. It converts delivered quantity into those SKU units (2 kg delivered to a 250 g SKU adds 8). Set it to `"delivered_quantity"` to add the numeric Delivered Quantity literally (the same example adds 2), if the assignment wording is interpreted as a raw numeric addition.
- `ALLOW_PACK_MULTIPLE_MATCH = False` is the default: incompatible pack sizes remain in Manual Review. Set it to `True` to allow a smaller farmer pack to map to the closest larger catalogue pack when the sizes are an integer multiple, pack count reconciles with delivered quantity, and the name/category match is strong. For the provided Rose Apple row, this selects 500 g (4 catalogue units from 2 kg), not 1 kg. This choice is opt-in because it assumes the delivered product can be represented by a larger catalogue SKU.