"""Statement parsing and the decisions made during one import."""

from collections import Counter, defaultdict, deque
from dataclasses import dataclass, field
from datetime import date, datetime, time
from decimal import Decimal, InvalidOperation
from hashlib import sha256
import json
import re
from uuid import uuid4

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel


def normalize(text):
    return " ".join(text.split()).casefold()


@dataclass(frozen=True)
class Transaction:
    key: str
    when: datetime
    description: str
    amount: Decimal
    currency: str

    @property
    def vendor(self):
        return normalize(self.description)


@dataclass(frozen=True)
class Tags:
    main: str = ""
    additional: tuple[str, ...] = ()


@dataclass
class Catalog:
    colors: dict[str, str] = field(default_factory=dict)
    vendors: dict[str, tuple[str, Tags]] = field(default_factory=dict)

    def defaults(self, transaction):
        return self.vendors.get(transaction.vendor, ("", Tags()))[1]

    def canonical(self, name):
        name = " ".join(name.split())
        if not name or len(name) > 80:
            raise ValueError("Enter a tag name between 1 and 80 characters.")
        return next((tag for tag in self.colors if tag.casefold() == name.casefold()), name)

    def copy(self):
        return Catalog(self.colors.copy(), self.vendors.copy())


@dataclass(frozen=True)
class SpendingRow:
    when: datetime
    description: str
    amount: Decimal
    currency: str
    tags: Tags
    source_keys: tuple[str, ...]


def cash_row(date_text, amount_text, currency, tags, *, month):
    if month not in range(1, 13):
        raise ValueError("Select a month.")
    date_text = date_text.strip()
    today = date.today()
    try:
        if date_text:
            when = datetime.strptime(date_text, "%Y-%m-%d")
        else:
            day = today.day if month == today.month else 1
            when = datetime(today.year, month, day)
        if when.year < 1900:
            raise ValueError
    except ValueError as error:
        raise ValueError("Enter a date in YYYY-MM-DD format from 1900 onward, or leave it blank.") from error
    if when.month != month:
        raise ValueError("The date must be in the selected month.")

    raw_amount = amount_text.strip().replace(",", ".")
    if not re.fullmatch(r"(?:\d+(?:\.\d+)?|\.\d+)", raw_amount):
        raise ValueError("Enter a positive cash amount.")
    amount = Decimal(raw_amount)
    if not 0 < float(amount) < 1e308:
        raise ValueError("Enter a positive cash amount within Excel's numeric range.")
    currency = currency.strip().upper()
    if not re.fullmatch(r"[A-Z]{3}", currency):
        raise ValueError("Enter a three-letter currency code, such as RON.")
    if not tags.main:
        raise ValueError("Select a main tag.")
    return SpendingRow(when, "Cash", amount, currency, tags, (f"cash:{uuid4().hex}",))


def read_date(value, epoch):
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, time.min)
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        date = from_excel(value, epoch)
        if isinstance(date, datetime):
            return date
    if isinstance(value, str):
        return datetime.fromisoformat(value.strip())
    raise ValueError("expected a date or date and time")


def read_statement(path):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        for sheet in workbook:
            rows = sheet.values
            header = {str(value).strip().casefold(): i for i, value in enumerate(next(rows, ()))}
            if {"description", "amount", "currency"} <= header.keys() and (
                "completed date" in header or "started date" in header
            ):
                return parse_rows(rows, header, workbook.epoch)
        raise ValueError("No worksheet has Description, Amount, Currency, and a Completed Date or Started Date column.")
    finally:
        workbook.close()


def parse_rows(rows, header, epoch):
    transactions = []
    occurrences = Counter()
    for line, row in enumerate(rows, 2):
        if all(value is None for value in row):
            continue
        fields = {name: row[index] for name, index in header.items() if index < len(row) and name != "none"}
        field_name = "Amount"
        try:
            amount = Decimal(str(fields.get("amount")))
            if not amount.is_finite() or not -1e308 < float(amount) < 1e308:
                raise ValueError("expected a finite Excel number")
            if not amount:
                continue
            field_name = "Completed Date"
            date_value = fields.get("completed date")
            if date_value is None or isinstance(date_value, str) and not date_value.strip():
                field_name = "Started Date"
                date_value = fields.get("started date")
            when = read_date(date_value, epoch)
            if when.tzinfo is not None or when.year < 1900:
                raise ValueError("expected a local Excel date from 1900 onward")
            field_name = "Description"
            description = fields.get("description")
            if not isinstance(description, str) or not description.strip():
                raise ValueError("expected a description")
            field_name = "Currency"
            currency = str(fields.get("currency", "")).strip().upper()
            if not re.fullmatch(r"[A-Z]{3}", currency):
                raise ValueError("expected a three-letter currency code")
        except (InvalidOperation, OverflowError, TypeError, ValueError) as error:
            raise ValueError(f"Row {line}, {field_name}: {error}") from error

        identity = {
            name: fields.get(name)
            for name in ("type", "product", "started date", "completed date", "fee", "state")
        }
        identity.update(description=description, amount=str(amount.normalize()), currency=currency)
        digest = sha256(json.dumps(identity, default=str, sort_keys=True).encode("utf-8")).hexdigest()
        occurrences[digest] += 1
        transactions.append(Transaction(f"{digest}:{occurrences[digest]}", when, description, amount, currency))
    return transactions


class ImportSession:
    def __init__(self, transactions, catalog, yearly_catalogs):
        self.pending = deque(transactions)
        self.total = len(transactions)
        self.catalog = catalog
        self.yearly_catalogs = yearly_catalogs
        self.vendor_changes = defaultdict(dict)
        self.rows = []
        self.stash = []
        self.dropped = 0

    def checkpoint(self):
        return (
            tuple(self.pending), tuple(self.stash), len(self.rows), self.dropped,
            self.catalog.colors.copy(), {year: rules.copy() for year, rules in self.vendor_changes.items()},
        )

    def restore(self, checkpoint):
        pending, stash, row_count, self.dropped, colors, vendor_changes = checkpoint
        self.pending = deque(pending)
        self.stash = list(stash)
        del self.rows[row_count:]
        self.catalog.colors = colors
        self.vendor_changes = defaultdict(dict, vendor_changes)

    @property
    def current(self):
        return self.pending[0] if self.pending else None

    @property
    def net_spending(self):
        return -sum((item.amount for item in self.stash), Decimal(0))

    def defaults(self, item):
        year = item.when.year
        base_year = max((existing for existing in self.yearly_catalogs if existing <= year), default=0)
        for staged_year in sorted(self.vendor_changes, reverse=True):
            if base_year <= staged_year <= year and item.vendor in self.vendor_changes[staged_year]:
                change = self.vendor_changes[staged_year][item.vendor]
                return change[1] if change else Tags()
        return self.yearly_catalogs[base_year].defaults(item) if base_year else Tags()

    def save_transaction(self, tags, remembered, colors):
        item = self.current
        if item.amount >= 0 or not tags.main:
            raise ValueError("Select a main tag for an outgoing transaction.")
        self.catalog.colors.update(colors)
        rule = (item.description, remembered) if remembered.main or remembered.additional else None
        self.vendor_changes[item.when.year][item.vendor] = rule
        self.rows.append(SpendingRow(item.when, item.description, -item.amount, item.currency, tags, (item.key,)))
        self.pending.popleft()

    def drop(self):
        self.pending.popleft()
        self.dropped += 1

    def add_to_split(self):
        if self.stash and self.stash[0].currency != self.current.currency:
            raise ValueError("A split uses one currency. Finish this split before adding a different currency.")
        self.stash.append(self.pending.popleft())

    def remove_from_split(self, index):
        self.pending.appendleft(self.stash.pop(index))

    def cancel_split(self):
        self.pending.extendleft(reversed(self.stash))
        self.stash.clear()

    def finish_split(self, description, tags, colors):
        if not self.stash or not tags.main:
            raise ValueError("Add a transaction and select a main tag for the split.")
        first = self.stash[0]
        self.catalog.colors.update(colors)
        self.rows.append(SpendingRow(
            first.when, description.strip() or "Split", self.net_spending, first.currency,
            tags, tuple(item.key for item in self.stash),
        ))
        self.stash.clear()
