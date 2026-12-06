# Product Stock Sync – Farmer Extract → Product Excel

Automated solution that updates an e-commerce **Product Excel** (catalogue) using a **Farmer Extract Excel** (delivery sheet).

| Field | Rule |
|---|---|
| Sale Price | Overwritten with the farmer's Sale Price |
| MRP | Overwritten with the farmer's MRP |
| Stock | Existing stock **+** delivered quantity |

Everything else in the Product Excel is left exactly as it was (all other columns, formatting, column widths and filters).

---

## Results on the provided files

| Farmer product | Result | Matched to | Change |
|---|---|---|---|
| Palak | ✅ Updated | Palak / Spinach – Natural | Stock 990 → 1035 |
| Yellow Capsicum (0.25 kg packs) | ✅ Updated | Yellow Capsicum – Natural, **250 g** variant | Price 69 → 55, MRP 70 → 55, Stock 0 → 8 |
| Raw Banana | ✅ Updated | Raw Banana (For Curry) – Natural | Price 25 → 21, Stock 1 → 5 |
| Papaya | ✅ Updated | Papaya (950–1050 gm) | Stock 3 → 8 |
| Rose Apple (0.25 kg packs) | ⚠️ Manual review | Rose Apple/Panneer – catalogue only has 500 g and 1 kg | Not updated |
| Cauliflower, Lettuce Green, Mint Leaves, Beetroot Ooty | 🆕 New products | Not in catalogue | Not updated |

- **Updated file:** `Product Details XL - Updated.xlsx`
- **Full report:** `Match Report 20261206_0920.xlsx`. It has tabs for Summary, Updated (old vs new values), Manual Review, Unmatched – New Products, and Data Issues.
- **Integrity check:** PASSED. Only 7 cells changed, all in Sale Price / MRP / Stock.

---

## Approach

### 1. Reading the files safely
- The files are named `.xls` but are really `.xlsx` inside. The script checks the file's content, not its extension. Genuine old `.xls` files are also supported.
- Column headers are found by name, not position, with alternative spellings set in `config.json` (e.g. `Delivered Qnty` / `Delivered Quantity`). Reordered columns still work.
- Formula cells (e.g. `Count of Pack = D2/G2`) are read as their calculated values.

### 2. Intelligent product matching
Each name is cleaned before comparing:
- Lower-case, Hindi script removed, punctuation removed
- Filler words dropped (`natural`, `fresh`, `pc`, …) and marketing text dropped (`(25 rs refund on glass jar return)`, `(Day After Delivery)`, …)
- Plurals made singular (`bananas` → `banana`, `leaves` → `leaf`)
- Alternative names split out: `Palak / Spinach` → `palak`, `spinach`
- Hindi/English synonyms applied: `papita` → `papaya`, `pudina` → `mint`, `gobhi` → `cauliflower`, …

Each pair is then scored with **RapidFuzz** (token-sort + token-set similarity). This handles **spelling mistakes** (`capsicum yelow`), **word order** (`Banana Raw`) and **extra words** (`Raw Banana (For Curry)`).

Safety checks stop wrong matches:
- **Key-word check:** the important word must exist in both names. This stops *Mint Leaves → Mango Leaves* and *Cauliflower → Banana Flower*.
- **Category check:** a vegetable won't match a drink (*Beetroot → Beetroot Kanji Drink*).
- **Unit check:** kg won't match ml.
- **Runner-up check:** if the second-best product is too close, it's sent to review instead of guessing.

### 3. Picking the correct size variant
One product can have many variants (Yellow Capsicum has 250 g and 500 g). Pack sizes are converted to a common unit (grams / ml / count) and the variant with the same pack size is chosen. Piece items with a weight in the variant name (`950 - 1050 gm`) are also handled.

### 4. Decision for every farmer product
| Score | Action |
|---|---|
| ≥ 88, clear winner, size found | **Updated automatically** |
| 65 – 88, close second option, size not found, or bad data | **Manual Review** (not updated) |
| < 65 | **Unmatched / New Product** (not updated) |

### 5. Stock calculation
The catalogue counts stock in **packs** (each row is one sellable variant), while the farmer sheet gives deliveries in kg or pieces. So the delivered quantity is converted into packs of that variant. For example, 2 kg into a 250 g variant = **+8**, which matches the farmer's own `Count of Pack`. To add the raw delivered number instead, set `"stock_mode": "raw"` in `config.json` or run with `--stock-mode raw`.

### 6. Missing values and data problems
| Problem | What happens |
|---|---|
| Sale Price / MRP blank or not a number (`"abc"`) | Existing value kept, logged |
| Prices written as text (`"₹ 120"`, `"1,050"`) | Cleaned and used |
| Delivered quantity missing | Prices updated, stock unchanged, logged |
| Negative numbers | Ignored, logged |
| Sale Price higher than MRP | Sent to Manual Review |
| Blank product name | Row skipped, logged |
| Same product twice in farmer sheet | Quantities added together, logged |
| Duplicate item codes in catalogue | Logged; such rows go to review if matched |

All of these appear in the **Data Issues** tab of the report.

### 7. Safety and reusability
- **Original file is never changed.** A new `- Updated.xlsx` file is written.
- **Integrity check:** after saving, every cell is compared with the original. The run fails if anything other than Sale Price / MRP / Stock changed.
- **No double counting:** the script remembers which farmer files were already applied and refuses to add the same delivery twice (use `--force` to override).
- **Learns from review:** decisions written in `overrides.csv` are applied automatically on every future run.
- **No code changes for new data:** thresholds, synonyms, units and column names all live in `config.json`.

---

## Tools used
- **Python 3**
- **openpyxl**: reads and writes Excel while keeping formatting
- **RapidFuzz**: fast fuzzy text matching
- **xlrd**: only for genuine old `.xls` files
- **Google Colab**: used to run it (no local setup needed)

---

## How to run

### Option A – Google Colab (no installation)
Paste each block into its own cell and run:

```python
!git clone https://github.com/ishaanchowdhury1/product-stock-sync.git
%cd product-stock-sync
!pip install -q -r requirements.txt
```

```python
!python update_products.py --products "Product Details XL.xls" --farmer "Farmer Extract XL.xls"
```

The results appear in the `output/` folder.

### Option B – Your own computer
```bash
pip install -r requirements.txt
python update_products.py --products "Product Details XL.xls" --farmer "Farmer Extract XL.xls"
```

**Even simpler for next time:** put the two files in a folder called `input/` (one name containing "product", the other "farmer") and just run:
```bash
python update_products.py
```

### Options
| Option | Meaning |
|---|---|
| `--out folder` | Where to save results (default `output`) |
| `--stock-mode packs` / `raw` | How stock is added (default `packs`) |
| `--dry-run` | Only create the report; don't write the updated file |
| `--force` | Allow applying the same farmer file again |
| `--overrides file.csv` | Use manual decisions (default `overrides.csv`) |
| `--config file.json` | Use a different settings file |

---

## Handling Manual Review items
1. Open the **Manual Review** tab in the match report. Each row shows the reason and the top 3 suggested catalogue products with their item codes.
2. Add your decision to `overrides.csv`:
   ```csv
   farmer_product_name,item_code,action
   Rose Apple,22000,MATCH
   Mint Leaves,,NEW
   ```
   `MATCH` = update this item code, `NEW` = new product, `SKIP` = ignore.
3. Run the script again with `--force`. Those decisions are now applied automatically every time.

---

## Files
| File | Purpose |
|---|---|
| `update_products.py` | Main script |
| `config.json` | All settings: column names, thresholds, synonyms, units |
| `overrides.csv` | Manual decisions from review |
| `requirements.txt` | Python libraries |
| `Product Details XL.xls`, `Farmer Extract XL.xls` | Input files provided |
| `Product Details XL - Updated.xlsx` | **Updated Product Excel (deliverable)** |
| `Match Report 20261206_0920.xlsx` | Detailed match report |

---

**Author:** Ishaan Chowdhury
