"""Reading a priced BOQ from CSV, and the money maths behind it.

Money is handled with Decimal in Python so the totals I print match the
formulas I write into the workbook. Each line amount is rounded to cents,
the same way the Excel formula rounds it.
"""

from __future__ import annotations

import csv
import re
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

CENT = Decimal("0.01")

# Column names I accept in the CSV, mapped to the field they fill.
ALIASES = {
    "trade": "trade",
    "section": "trade",
    "ref": "ref",
    "item": "ref",
    "item_ref": "ref",
    "description": "description",
    "desc": "description",
    "unit": "unit",
    "quantity": "quantity",
    "qty": "quantity",
    "rate": "rate",
    "unit_rate": "rate",
    "price": "rate",
}

REQUIRED = ("trade", "description", "unit", "quantity")


class BoqError(ValueError):
    """Raised when the CSV cannot be turned into a BOQ."""


@dataclass
class Item:
    trade: str
    ref: str
    description: str
    unit: str
    quantity: Decimal
    rate: Decimal | None  # None means unpriced, which is allowed but flagged

    @property
    def amount(self) -> Decimal | None:
        if self.rate is None:
            return None
        return (self.quantity * self.rate).quantize(CENT, rounding=ROUND_HALF_UP)


@dataclass
class Boq:
    items: list[Item] = field(default_factory=list)

    @property
    def trades(self) -> list[str]:
        """Trade names in the order they first appear in the file."""
        seen: list[str] = []
        for item in self.items:
            if item.trade not in seen:
                seen.append(item.trade)
        return seen

    def items_for(self, trade: str) -> list[Item]:
        return [item for item in self.items if item.trade == trade]

    def subtotal(self, trade: str) -> Decimal:
        total = Decimal("0")
        for item in self.items_for(trade):
            if item.amount is not None:
                total += item.amount
        return total

    @property
    def unpriced(self) -> list[Item]:
        return [item for item in self.items if item.rate is None]

    def totals(self, contingency_pct: Decimal, gst_pct: Decimal) -> dict[str, Decimal]:
        """The same chain of totals the Summary sheet calculates."""
        subtotal = sum((self.subtotal(t) for t in self.trades), Decimal("0"))
        contingency = (subtotal * contingency_pct / 100).quantize(
            CENT, rounding=ROUND_HALF_UP
        )
        before_gst = subtotal + contingency
        gst = (before_gst * gst_pct / 100).quantize(CENT, rounding=ROUND_HALF_UP)
        return {
            "subtotal": subtotal,
            "contingency": contingency,
            "before_gst": before_gst,
            "gst": gst,
            "grand_total": before_gst + gst,
        }


def _parse_decimal(raw: str, line: int, field_name: str) -> Decimal:
    cleaned = raw.strip().replace(",", "").replace("$", "").replace("SGD", "").strip()
    try:
        return Decimal(cleaned)
    except InvalidOperation:
        raise BoqError(
            f"line {line}: {field_name} value {raw!r} is not a number"
        ) from None


def load_csv(path: str | Path) -> Boq:
    """Load a BOQ CSV. Blank rate means unpriced. Anything else wrong is an error."""
    path = Path(path)
    if not path.exists():
        raise BoqError(f"file not found: {path}")
    with path.open(newline="", encoding="utf-8-sig") as handle:
        rows = list(csv.reader(handle))
    if not rows:
        raise BoqError("the file is empty")

    header = [ALIASES.get(cell.strip().lower(), "") for cell in rows[0]]
    missing = [name for name in REQUIRED if name not in header]
    if missing:
        raise BoqError(
            "missing column(s): "
            + ", ".join(missing)
            + ". Expected a header row like: trade,ref,description,unit,quantity,rate"
        )

    boq = Boq()
    for line, row in enumerate(rows[1:], start=2):
        if not any(cell.strip() for cell in row):
            continue
        values = {}
        for index, field_name in enumerate(header):
            if field_name and index < len(row):
                values[field_name] = row[index].strip()
        for name in REQUIRED:
            if not values.get(name):
                raise BoqError(f"line {line}: {name} is blank")
        quantity = _parse_decimal(values["quantity"], line, "quantity")
        if quantity < 0:
            raise BoqError(f"line {line}: quantity cannot be negative")
        rate = None
        if values.get("rate"):
            rate = _parse_decimal(values["rate"], line, "rate")
            if rate < 0:
                raise BoqError(f"line {line}: rate cannot be negative")
        boq.items.append(
            Item(
                trade=values["trade"],
                ref=values.get("ref", ""),
                description=values["description"],
                unit=values["unit"],
                quantity=quantity,
                rate=rate,
            )
        )
    if not boq.items:
        raise BoqError("no BOQ items found under the header row")
    return boq


def sheet_name(trade: str, taken: set[str]) -> str:
    """A safe Excel sheet name for a trade: no banned characters, max 31 chars."""
    name = re.sub(r"[\[\]:*?/\\]", "-", trade).strip() or "Trade"
    name = name[:31].rstrip()
    base, suffix = name, 2
    while name.lower() in {t.lower() for t in taken} or name.lower() in (
        "cover",
        "summary",
    ):
        tail = f" ({suffix})"
        name = base[: 31 - len(tail)].rstrip() + tail
        suffix += 1
    taken.add(name)
    return name
