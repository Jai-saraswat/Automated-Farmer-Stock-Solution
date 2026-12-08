# main.py
# Install: python -m pip install pandas openpyxl rapidfuzz lxml filelock
#
# python main.py
# python main.py preview --stock-in-packs
# python main.py apply --stock-in-packs --review --reviewer Jai
# python main.py status
# python main.py rollback

import argparse
import hashlib
import json
import os
import shutil
import sys
import tempfile
from collections import Counter
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from uuid import uuid4

import pandas as pd
from filelock import FileLock, Timeout

from scripts.alias_dictionary import (
    ALIAS_PATH,
    approve_alias,
    load_approved_aliases,
    record_alias_proposal,
)
from scripts.export_catalogue import export_catalogue
from scripts.load_data import DATA_DIR, load_data
from scripts.matcher import match_products
from scripts.overwrite_catalogue import overwrite_catalogue


ROOT = Path(__file__).resolve().parent
LIVE = ROOT / "Product Catalogue.xlsx"
RUNS = ROOT / "runs"
REVISIONS = RUNS / "revisions"
STATE = RUNS / "catalogue_state.json"

PRODUCT_FILE = "Product Details XL.xls"
FARMER_FILE = "Farmer Extract XL.xls"
UPDATE_COLUMNS = ["price", "mrp_price", "stock"]

MINIMUM_SCORE = 65
TOP_N = 5


def timestamp():
    return datetime.now(timezone.utc).isoformat()


def digest(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest() if hasattr(
            hashlib, "file_digest"
        ) else hashlib.sha256(stream.read()).hexdigest()


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8"))


def atomic_write(path, *, content=None, source=None):
    """Replace a file using a temporary file on the same filesystem."""
    fd, name = tempfile.mkstemp(dir=path.parent, prefix=f".{path.name}-")
    temporary = Path(name)

    try:
        with os.fdopen(fd, "wb") as output:
            if source is None:
                output.write(content)
            else:
                with source.open("rb") as original:
                    shutil.copyfileobj(original, output)
            output.flush()
            os.fsync(output.fileno())

        os.replace(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)


def save_state(state):
    text = json.dumps(state, ensure_ascii=False, indent=2) + "\n"
    atomic_write(STATE, content=text.encode("utf-8"))


def revision_dir(revision_id):
    return REVISIONS / revision_id


def snapshot(revision_id):
    return revision_dir(revision_id) / LIVE.name


def revision_record(revision_id):
    return read_json(revision_dir(revision_id) / "manifest.json")


def snapshot_hash(revision_id):
    if revision_id is None:
        return None

    expected = revision_record(revision_id)["workbook_sha256"]
    if digest(snapshot(revision_id)) != expected:
        raise ValueError(f"Snapshot {revision_id} failed its integrity check.")
    return expected


def recover_pending(state):
    pending = state["pending"]
    if pending is None:
        return state

    previous = state["head"]
    target = pending["to"]
    previous_hash = snapshot_hash(previous)
    target_hash = snapshot_hash(target)
    live_hash = digest(LIVE) if LIVE.exists() else None

    if live_hash != target_hash:
        if live_hash != previous_hash:
            raise ValueError(
                f"{LIVE.name} changed outside this program. "
                "Keep a copy of it before restoring the last known snapshot."
            )

        try:
            atomic_write(LIVE, source=snapshot(target))
        except PermissionError:
            raise ValueError(
                f"Could not replace {LIVE.name}. Close it in Excel and rerun "
                "the command to finish the recorded operation."
            ) from None

    state["head"] = target
    state["events"].append(pending)
    state["pending"] = None
    save_state(state)
    return state


def transition(state, target, action):
    state["pending"] = {
        "action": action,
        "from": state["head"],
        "to": target,
        "timestamp": timestamp(),
    }
    save_state(state)
    return recover_pending(state)


def open_catalogue_state():
    if STATE.exists():
        state = read_json(STATE)
    else:
        if LIVE.exists():
            raise ValueError(
                f"{LIVE.name} already exists without a journal. "
                "Move that workbook aside before initializing this project."
            )

        revision_id = uuid4().hex
        folder = revision_dir(revision_id)
        folder.mkdir()
        original = DATA_DIR / PRODUCT_FILE
        shutil.copyfile(original, snapshot(revision_id))

        record = {
            "parent": None,
            "batch_id": None,
            "applied_rows": [],
            "workbook_sha256": digest(snapshot(revision_id)),
        }
        (folder / "manifest.json").write_text(
            json.dumps(record, indent=2) + "\n", encoding="utf-8"
        )

        state = {"head": None, "pending": None, "events": []}
        return transition(state, revision_id, "initialize")

    state = recover_pending(state)
    head = state["head"]

    if not LIVE.exists() or digest(LIVE) != snapshot_hash(head):
        raise ValueError(
            f"{LIVE.name} differs from the committed snapshot. "
            "Check whether it was edited or moved outside the program."
        )

    return state


def applied_rows_for_batch(head, batch_id):
    applied_rows = {}

    while head is not None:
        record = revision_record(head)
        if record["batch_id"] == batch_id:
            for entry in record["applied_rows"]:
                applied_rows[entry["farmer_excel_row"]] = entry["item_code"]
        head = record["parent"]

    return applied_rows


def nonnegative_number(value, field):
    try:
        number = Decimal(str(value))
    except InvalidOperation:
        raise ValueError(f"{field} must be numeric.") from None

    if not number.is_finite() or number < 0:
        raise ValueError(f"{field} must be finite and nonnegative.")

    return number


def select_candidate(candidates, review):
    compatible = candidates.loc[
        candidates["rank"].notna() & candidates["pack_status"].eq("same")
    ]

    if len(compatible) == 1:
        candidate = compatible.iloc[0]
        if candidate["status"] == "review_candidate" and candidate["name_score"] == 100:
            return candidate, "automatic"

    if not review or compatible.empty:
        return None, ""

    choices = {str(int(row["rank"])): row for _, row in compatible.iterrows()}

    while True:
        answer = input(f"Approve rank [{', '.join(choices)}] or Enter to skip: ").strip()
        if not answer:
            return None, ""
        if answer in choices:
            return choices[answer], "manual"
        print("Enter a listed rank with a compatible pack.")


def plan_update(delivery, current, candidate, approval):
    delivered = nonnegative_number(delivery["Delivered Qnty"], "Delivered quantity")
    pack_size = nonnegative_number(delivery["Pack Size"], "Pack size")
    sale_price = nonnegative_number(delivery["Sale Price"], "Sale Price")
    mrp = nonnegative_number(delivery["MRP"], "MRP")
    stock = nonnegative_number(current["stock"], "Existing stock")

    if pack_size == 0:
        raise ValueError("Pack size must be positive.")
    if sale_price > mrp:
        raise ValueError("Sale Price exceeds MRP.")
    if stock != stock.to_integral_value():
        raise ValueError("Existing stock is fractional under the pack-count rule.")

    packs, remainder = divmod(delivered, pack_size)
    if remainder:
        raise ValueError("Delivered quantity does not make a whole number of packs.")

    return {
        "item_code": candidate["item_code"],
        "approval": approval,
        "name_score": candidate["name_score"],
        "matched_name_key": candidate["matched_name_key"],
        "delivered": delivered,
        "pack_size": pack_size,
        "unit": delivery["Unit"],
        "stock_increment": packs,
        "old_price": current["price"],
        "price": sale_price,
        "old_mrp_price": current["mrp_price"],
        "mrp_price": mrp,
        "old_stock": stock,
        "stock": stock + packs,
    }


def review_alias(decision, change, batch_id, reviewer):
    observed = decision["farmer_product"]
    canonical = change["matched_name_key"]

    print(f"\nSuggested alias | {observed!r} → {canonical!r}")
    answer = input("Save alias [approve/pending/skip]: ").strip().casefold()
    if answer not in {"approve", "pending"}:
        return

    try:
        proposal = record_alias_proposal(
            observed,
            canonical,
            delivery_ref=f"{batch_id}:row {decision['farmer_excel_row']}",
            item_code=str(change["item_code"]),
        )
        if proposal["status"] == "approved":
            print("Alias is already approved.")
        elif answer == "approve":
            approve_alias(observed, reviewer=reviewer)
            print("Alias approved for future runs.")
        else:
            print("Alias saved as pending.")
    except (OSError, ValueError) as error:
        print(f"Alias was not changed: {error}", file=sys.stderr)


def process_batch(args, state):
    run_id = uuid4().hex
    staging = RUNS / f".staging-{run_id}"
    staging.mkdir()
    alias_reviews = []

    try:
        inputs = staging / "inputs"
        inputs.mkdir()
        parent = state["head"]
        source = inputs / PRODUCT_FILE
        farmer_file = inputs / FARMER_FILE

        shutil.copyfile(snapshot(parent), source)
        shutil.copyfile(args.data_dir / FARMER_FILE, farmer_file)
        batch_id = digest(farmer_file)

        alias_snapshot = inputs / "product_aliases.json"
        if ALIAS_PATH.exists():
            shutil.copyfile(ALIAS_PATH, alias_snapshot)
        else:
            alias_snapshot.write_text(
                '{"pending": {}, "approved": {}}\n', encoding="utf-8"
            )

        catalogue, _ = load_data(inputs, standardize_units=False)
        matching_catalogue, farmer = load_data(inputs)

        raw_codes = pd.read_excel(
            source,
            sheet_name="Products",
            engine="openpyxl",
            usecols=["item_code"],
            keep_default_na=False,
        )["item_code"]
        catalogue_code_counts = Counter(raw_codes)

        already_applied = applied_rows_for_batch(parent, batch_id)
        committed_codes = set(already_applied.values())

        matches = match_products(
            farmer,
            matching_catalogue,
            alias_path=alias_snapshot,
            minimum_score=MINIMUM_SCORE,
            top_n=TOP_N,
        )
        groups = dict(tuple(matches.groupby("farmer_excel_row", sort=False)))

        print(f"Loaded {len(catalogue)} catalogue items and {len(farmer)} delivery rows.")
        print(f"Batch {batch_id[:12]} | mode {args.command}", flush=True)

        decisions = []
        selected = []

        for row_number in range(2, len(farmer) + 2):
            candidates = groups.get(row_number)
            if candidates is None:
                raise ValueError(f"Matcher returned no result for delivery row {row_number}.")

            first = candidates.iloc[0]
            status = first["status"]
            decision = {
                "farmer_excel_row": row_number,
                "farmer_product": first["farmer_product"],
                "match_status": status,
                "decision": status,
                "item_code": "",
                "reviewer": "",
                "reason": "",
            }
            decisions.append(decision)

            if row_number in already_applied:
                code = already_applied[row_number]
                decision.update(decision="already_applied", item_code=code)
                print(f"\nRow {row_number} | {first['farmer_product']} | already applied ({code})")
                continue

            print(
                f"\nRow {row_number} | {first['farmer_product']} | "
                f"{first['farmer_pack_size']} {first['farmer_unit']} | {status}",
                flush=True,
            )

            visible = candidates.loc[candidates["rank"].notna()]
            if not visible.empty:
                print(visible[[
                    "rank", "item_code", "catalogue_product", "catalogue_variant",
                    "catalogue_pack_size", "catalogue_unit", "name_score", "pack_status",
                ]].to_string(index=False), flush=True)

            candidate, approval = select_candidate(candidates, args.review)
            if candidate is None:
                decision["reason"] = {
                    "unmatched": "No candidate cleared the name cutoff.",
                    "check_pack": "No visible candidate has a compatible pack.",
                }.get(status, "Awaiting a manual selection.")
                continue

            decision["item_code"] = candidate["item_code"]
            if approval == "manual":
                decision["reviewer"] = args.reviewer

            selected.append((decision, candidate, approval))

        target_counts = Counter(candidate["item_code"] for _, candidate, _ in selected)
        audit = []

        for decision, candidate, approval in selected:
            row = decision["farmer_excel_row"]
            code = candidate["item_code"]

            try:
                if target_counts[code] > 1 or str(code) in committed_codes:
                    raise ValueError("Multiple deliveries in this batch target this item code.")
                if catalogue_code_counts[code] != 1:
                    raise ValueError("Item code does not identify one original catalogue row.")
                if not args.stock_in_packs:
                    raise ValueError("Stock unit is unconfirmed. Use --stock-in-packs if applicable.")

                change = plan_update(farmer.iloc[row - 2], catalogue.loc[code], candidate, approval)
            except ValueError as error:
                decision.update(decision="held", reason=str(error))
                print(f"Row {row} held | {error}", flush=True)
                continue

            decision["decision"] = "applied" if args.command == "apply" else "previewed"
            audit.append({"farmer_excel_row": row, **change})
            print(
                f"Row {row} | {code} | "
                f"stock {change['old_stock']} + {change['stock_increment']} = {change['stock']} | "
                f"price {change['old_price']} → {change['price']} | "
                f"MRP {change['old_mrp_price']} → {change['mrp_price']}",
                flush=True,
            )

            if approval == "manual" and change["name_score"] < 100:
                alias_reviews.append((decision, change))

        audit_df = pd.DataFrame(audit, columns=[
            "farmer_excel_row", "item_code", "approval", "name_score", "matched_name_key",
            "delivered", "pack_size", "unit", "stock_increment",
            "old_price", "price", "old_mrp_price", "mrp_price", "old_stock", "stock",
        ])
        decisions_df = pd.DataFrame(decisions, columns=[
            "farmer_excel_row", "farmer_product", "match_status",
            "decision", "item_code", "reviewer", "reason",
        ])

        matches.to_csv(staging / "candidates.csv", index=False, encoding="utf-8-sig")
        decisions_df.to_csv(staging / "decisions.csv", index=False, encoding="utf-8-sig")
        audit_df.to_csv(staging / "update_audit.csv", index=False, encoding="utf-8-sig")

        for status in ("unmatched", "ambiguous", "check_pack"):
            matches.loc[matches["status"].eq(status)].to_csv(
                staging / f"{status}.csv", index=False, encoding="utf-8-sig"
            )

        decisions_df.loc[decisions_df["decision"].eq("held")].to_csv(
            staging / "held.csv", index=False, encoding="utf-8-sig"
        )

        publish = args.command == "apply" and bool(audit)
        manifest = {
            "parent": parent,
            "batch_id": batch_id,
            "timestamp": timestamp(),
            "input_catalogue_sha256": digest(source),
            "alias_snapshot_sha256": digest(alias_snapshot),
            "aliases_used": load_approved_aliases(alias_snapshot),
            "minimum_score": MINIMUM_SCORE,
            "top_n": TOP_N,
            "stock_basis": "packs" if args.stock_in_packs else "unconfirmed",
            "applied_rows": [],
        }

        if publish:
            final_values = audit_df.set_index("item_code")[UPDATE_COLUMNS]
            updated = overwrite_catalogue(catalogue, final_values)

            export_catalogue(
                source,
                staging / LIVE.name,
                updated.loc[final_values.index, UPDATE_COLUMNS],
            )

            manifest["workbook_sha256"] = digest(staging / LIVE.name)
            manifest["applied_rows"] = [
                {
                    "farmer_excel_row": entry["farmer_excel_row"],
                    "item_code": str(entry["item_code"]),
                }
                for entry in audit
            ]

        (staging / "manifest.json").write_text(
            json.dumps(manifest, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
        )

        destination = revision_dir(run_id) if publish else RUNS / f"preview-{run_id}"
        staging.rename(destination)

        if publish:
            transition(state, run_id, "apply")
            print(f"\nUpdated live catalogue | {LIVE}")
        else:
            print("\nLive catalogue unchanged.")

        print(f"Deliveries accounted for | {len(decisions)}/{len(farmer)}")
        for decision, count in Counter(row["decision"] for row in decisions).items():
            print(f"  {decision.replace('_', ' ')} | {count}")
        print(f"Reports | {destination}")

    finally:
        if staging.exists():
            shutil.rmtree(staging)

    for decision, change in alias_reviews:
        review_alias(decision, change, batch_id, args.reviewer)


def parse_args():
    parser = argparse.ArgumentParser(description="Update or review the live product catalogue.")
    commands = parser.add_subparsers(dest="command")

    for command in ("preview", "apply"):
        mode = commands.add_parser(command, help=f"{command.capitalize()} delivery updates.")
        mode.add_argument("--data-dir", type=Path, default=DATA_DIR)
        mode.add_argument("--review", action="store_true", help="Review ambiguous matches live.")
        mode.add_argument("--reviewer", default="", help="Name recorded for manual review.")
        mode.add_argument("--stock-in-packs", action="store_true", help="Confirm stock counts packs.")

    commands.add_parser("status", help="Show the current catalogue and recent activity.")
    rollback = commands.add_parser("rollback", help="Restore the previous catalogue revision.")
    rollback.add_argument("--yes", action="store_true", help="Confirm rollback without a prompt.")

    args = parser.parse_args()
    if args.command is None:
        return parser.parse_args(["preview"])

    if args.command == "apply" and not args.stock_in_packs:
        parser.error("apply requires --stock-in-packs.")
    if getattr(args, "review", False) and not args.reviewer.strip():
        parser.error("--review requires --reviewer NAME.")

    return args


def main():
    args = parse_args()
    RUNS.mkdir(parents=True, exist_ok=True)
    REVISIONS.mkdir(parents=True, exist_ok=True)

    try:
        with FileLock(str(RUNS / ".catalogue.lock"), timeout=2):
            state = open_catalogue_state()

            if args.command == "status":
                print(f"Live catalogue | {LIVE}")
                print(f"Current revision | {state['head']}")
                for event in state["events"][-10:]:
                    print(f"{event['timestamp']} | {event['action']} | {event['to']}")
                return

            if args.command == "rollback":
                parent = revision_record(state["head"])["parent"]
                if parent is None:
                    print("The catalogue is already at its original revision.")
                    return

                print(f"Restore revision {parent} to {LIVE.name}?")
                if not args.yes and input("Type ROLLBACK to confirm: ").strip() != "ROLLBACK":
                    print("Rollback cancelled.")
                    return

                transition(state, parent, "rollback")
                print(f"Restored | {LIVE}")
                return

            process_batch(args, state)

    except Timeout:
        raise SystemExit("Another catalogue run is active. Try again when it finishes.") from None
    except (OSError, ValueError, EOFError) as error:
        raise SystemExit(f"Run stopped | {error}") from None
    except KeyboardInterrupt:
        raise SystemExit("\nRun cancelled. Use status to check the current revision.") from None


if __name__ == "__main__":
    main()