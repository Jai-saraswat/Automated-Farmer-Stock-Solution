import json
import re
import unicodedata
from datetime import datetime, timezone
from pathlib import Path


ALIAS_PATH = Path(__file__).resolve().parents[1] / "data" / "product_aliases.json"

VERIFIED_ALIASES = {
    "palak": "spinach",
    "पालक": "spinach",
    "mint leaves": "mint",
    "पुदीना": "mint",
}

PACK_SUFFIX = re.compile(
    r",\s*\d+(?:\.\d+)?\s*(?:pcs?|pieces?|kg|gms?|g|ml|ltr|l|bundles?|punnets?)\s*$",
    re.IGNORECASE,
)


def normalize_alias(text: str) -> str:
    text = unicodedata.normalize("NFKC", text).casefold().strip()
    text = PACK_SUFFIX.sub("", text)
    text = re.sub(r"\s+[-–—]\s+natural\s*$", "", text)

    text = "".join(
        " " if unicodedata.category(char).startswith(("P", "S")) else char
        for char in text
    )
    return " ".join(text.split())


def _read_dictionary(path: Path) -> dict:
    if not path.exists():
        return {"pending": {}, "approved": {}}

    return json.loads(path.read_text(encoding="utf-8"))


def _save_dictionary(path: Path, dictionary: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = path.with_suffix(".json.tmp")
    temporary_path.write_text(
        json.dumps(dictionary, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    temporary_path.replace(path)


def _approved_mappings(dictionary: dict) -> dict[str, str]:
    return {
        **VERIFIED_ALIASES,
        **{
            alias: entry["canonical_name"]
            for alias, entry in dictionary["approved"].items()
        },
    }


def load_approved_aliases(path: Path = ALIAS_PATH) -> dict[str, str]:
    return _approved_mappings(_read_dictionary(path))


def record_alias_proposal(
    observed_name: str,
    canonical_name: str,
    *,
    delivery_ref: str,
    item_code: str,
    path: Path = ALIAS_PATH,
) -> dict:
    alias = normalize_alias(observed_name)
    canonical = normalize_alias(canonical_name)

    if alias in {"", "null"} or canonical in {"", "null"}:
        raise ValueError("Both alias names must be present.")

    dictionary = _read_dictionary(path)
    approved = _approved_mappings(dictionary)
    canonical = approved.get(canonical, canonical)

    for status in ("approved", "pending"):
        existing = dictionary[status].get(alias)
        if existing is not None:
            if existing["canonical_name"] != canonical:
                raise ValueError(f"Alias {alias!r} already points to another name.")
            return existing

    if alias == canonical or alias in approved or alias in approved.values():
        raise ValueError(f"{alias!r} is already an approved alias or canonical name.")

    if not delivery_ref.strip() or not item_code.strip():
        raise ValueError("A delivery reference and candidate item code are required.")

    proposal = {
        "status": "pending",
        "observed_name": observed_name,
        "alias": alias,
        "canonical_name": canonical,
        "delivery_ref": delivery_ref.strip(),
        "item_code": item_code.strip(),
        "proposed_at": datetime.now(timezone.utc).isoformat(),
    }

    dictionary["pending"][alias] = proposal
    _save_dictionary(path, dictionary)
    return proposal


def approve_alias(
    observed_name: str,
    *,
    reviewer: str,
    path: Path = ALIAS_PATH,
) -> dict:
    if not reviewer.strip():
        raise ValueError("Reviewer name is required.")

    alias = normalize_alias(observed_name)
    dictionary = _read_dictionary(path)
    proposal = dictionary["pending"].get(alias)

    if proposal is None:
        raise ValueError(f"No pending proposal for {observed_name!r}.")

    approved = _approved_mappings(dictionary)
    canonical = proposal["canonical_name"]

    if alias in approved or alias in approved.values() or canonical in approved:
        raise ValueError("The proposed mapping conflicts with an approved mapping.")

    record = {
        **proposal,
        "status": "approved",
        "reviewer": reviewer.strip(),
        "approved_at": datetime.now(timezone.utc).isoformat(),
    }

    dictionary["approved"][alias] = record
    del dictionary["pending"][alias]
    _save_dictionary(path, dictionary)
    return record