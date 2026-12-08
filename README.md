# Automated Farmer Stock Solution

A Python CLI that reconciles farmer deliveries with an existing Excel product catalogue. It finds the sellable variant, overwrites its sale price and MRP, and adds the delivered quantity to stock. It updates a live workbook and keeps an audit trail so a reviewer can inspect or reverse a run.

## Quick start

Use Python **3.10 or later** and run these commands from the project root. Close the live workbook in Excel before applying changes or rolling them back.

```powershell
python -m pip install pandas openpyxl rapidfuzz lxml filelock
python main.py preview --stock-in-packs
python main.py apply --stock-in-packs --review --reviewer Jai
python main.py status
```

Use `--stock-in-packs` after confirming that catalogue stock counts sellable packs and that the incoming prices apply to the matched pack. Substitute your name for `Jai` when reviewing matches.

| Input file | Expected worksheet | Role |
|---|---|---|
| `data/Product Details XL.xls` | `Products` | Starting catalogue, variant sizes, stock and prices |
| `data/Farmer Extract XL.xls` | `Product Orders` | Delivered quantities, pack sizes and incoming prices |
| `data/product_aliases.json` | — | Optional dictionary created when an alias proposal is first saved |

The two supplied `.xls` files contain modern Excel workbook data. The loader uses `openpyxl` to read them. The first CLI run initializes **`Product Catalogue.xlsx`** in the project root from the supplied catalogue. Subsequent applies use the latest committed revision as their starting point.

## CLI commands

| Command | What happens |
|---|---|
| `python main.py` | Shows match candidates. Stock changes are held until the pack-count basis is confirmed. |
| `python main.py preview --stock-in-packs` | Displays proposed changes and saves preview reports without applying delivery updates. |
| `python main.py apply --stock-in-packs` | Publishes eligible automatic matches and reports unresolved rows. |
| `python main.py apply --stock-in-packs --review --reviewer Jai` | Lets the reviewer select a pack-compatible candidate for an unresolved match or press Enter to skip it. After a validated manual match, the CLI can propose an alias for future deliveries. |
| `python main.py status` | Shows the current workbook revision and recent activity. |
| `python main.py rollback` | Prompts for confirmation, then restores the previous catalogue revision. |

For a delivery file in a different folder, add `--data-dir PATH` after `preview` or `apply`. Keep the expected Farmer Extract filename in that folder.

## How the reconciliation works

1. **Prepare the inputs.** Pandas validates the expected columns and builds a working catalogue indexed by `item_code`. Equivalent duplicate item-code rows can be collapsed for matching. Conflicting duplicates are rejected, and an item code pointing to multiple original workbook rows is held before export. Working-data cleanup stays in memory.
2. **Match names and variants.** The matcher normalizes names, reuses approved aliases, and uses RapidFuzz to handle reordered words and spelling differences. Full name matches take priority. Pack sizes are compared in standard units such as grams or millilitres, with pieces, bundles and punnets kept distinct. A full name match with exactly one compatible pack can be applied automatically. Fuzzy or ambiguous matches require review.
3. **Validate the update.** The CLI uses `Delivered Qnty` to calculate the number of sellable packs. For example, **2,000 g delivered ÷ 250 g per pack = 8 packs**. Missing or invalid update values, incompatible packs, fractional pack counts, and conflicting delivery lines are held for review.
4. **Write and verify.** The export updates the original workbook structure in three fields only. It overwrites `price` from `Sale Price`, overwrites `mrp_price` from `MRP`, and adds the delivered pack count to `stock`. The export is reopened to verify the written values before the live workbook is replaced.

**Manual review example.** The first run produced both *Banana Flower* and *Raw Banana (For Curry)* as candidates for *Raw Banana*. A reviewer selected item code `22020` and approved the alias. The next run found that product automatically and still checked the one-piece variant. Saving an alias and approving a stock update are separate decisions.

## Outputs and traceability

| Output | Where to find it |
|---|---|
| Live updated Excel catalogue | `Product Catalogue.xlsx` |
| Applied snapshots and reports | `runs/revisions/<revision-id>/` |
| Preview and no-change run reports | `runs/preview-<run-id>/` |
| Outcome for every delivery row | `decisions.csv` |
| Before-and-after values and stock calculation | `update_audit.csv` |
| Separate exception reports | `unmatched.csv`, `ambiguous.csv`, `check_pack.csv`, `held.csv` |
| Ranked candidates and run inputs | `candidates.csv`, `manifest.json`, `inputs/` |

The batch fingerprint uses the Farmer Extract file's SHA-256 hash. Replaying the same file skips delivery rows already committed in the current revision history. A changed file has a different fingerprint. Rollback restores the previous workbook while preserving the revision history and approved aliases.

## Verified result on the supplied files

The final batch accounted for **9 deliveries**. It applied **3**, reported **4 unmatched**, and held **2 for pack review**.

| Product | Item code | Stock | Sale price | MRP |
|---|---|---:|---:|---:|
| Palak | `22004` | 990 → 1,035 | 29 → 29 | 30 → 30 |
| Yellow Capsicum, 250 g | `22014` | 0 → 8 | 69 → 55 | 70 → 55 |
| Raw Banana | `22020` | 1 → 5 | 25 → 21 | 25 → 25 |

Papaya was held because the delivery was measured by weight and the catalogue variant was sold by piece. Rose Apple was held because the delivery specified a 250 g pack and the available variants were 500 g and 1 kg.

The verified export retained **814 product rows and 14 columns**, with exactly **six cell values changed**. The Windows CLI test also confirmed that rollback restored the starting workbook byte for byte and replaying the applied batch left the live workbook's hash unchanged.
