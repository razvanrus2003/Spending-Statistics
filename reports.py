"""Read and update the yearly Excel workbooks."""

from calendar import month_name
from collections import defaultdict
from contextlib import contextmanager
from decimal import Decimal
import os
from pathlib import Path
import re
import tempfile

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.data_source import AxDataSource, StrData, StrRef, StrVal
from openpyxl.chart.series import DataPoint
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils.cell import absolute_coordinate, get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from spending import Catalog, Tags, normalize


MONTHS = tuple(month_name[i] for i in range(1, 13))
CATALOG = "Vendor Tags"
MONTHLY = "Monthly Spending"
COMPARISON = "Month Comparison"
HEADERS = ("Date", "Description", "Amount", "Main Tag", "Additional Tags", "Currency")
NUMBER_FORMAT = '#,##0.00;[Red]-#,##0.00;0.00'
NAVY = "172842"
BLUE = "2563EB"


def put(sheet, row, column, value):
    cell = sheet.cell(row, column)
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"
    return cell


def header(sheet, row, start, labels):
    for column, label in enumerate(labels, start):
        cell = put(sheet, row, column, label)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=NAVY)


def lines(value):
    return tuple(value.splitlines()) if value else ()


def read_catalog(sheet):
    catalog = Catalog()
    for tag, color, _, description, main, additional in sheet.iter_rows(
        min_row=2, max_col=6, values_only=True,
    ):
        if tag:
            catalog.colors[tag] = color or ""
        if description:
            catalog.vendors[normalize(description)] = (description, Tags(main or "", lines(additional)))
    return catalog


def write_catalog(sheet, catalog):
    for row in range(2, sheet.max_row + 1):
        for column in (1, 2, 4, 5, 6):
            if sheet.cell(row, column).value is not None:
                put(sheet, row, column, None)
    header(sheet, 1, 1, ("Tag", "Color"))
    header(sheet, 1, 4, ("Description", "Main Tag", "Additional Tags"))
    header(sheet, 1, 8, ("Source key", "Report sheet", "Report row"))
    for row, (tag, color) in enumerate(sorted(catalog.colors.items(), key=lambda item: item[0].casefold()), 2):
        put(sheet, row, 1, tag)
        cell = put(sheet, row, 2, color or None)
        cell.fill = PatternFill("solid", fgColor=color.removeprefix("#")) if color else PatternFill()
    for row, (description, tags) in enumerate(sorted(catalog.vendors.values(), key=lambda item: item[0].casefold()), 2):
        put(sheet, row, 4, description)
        put(sheet, row, 5, tags.main or None)
        put(sheet, row, 6, "\n".join(tags.additional) or None).alignment = Alignment(wrap_text=True)
    for column, width in {"A": 26, "B": 13, "C": 4, "D": 38, "E": 24, "F": 35}.items():
        sheet.column_dimensions[column].width = width
    sheet.column_dimensions.group("H", "J", hidden=True)
    sheet.freeze_panes = "A2"


def month_sheet(workbook, month):
    if month in workbook:
        sheet = workbook[month]
        if tuple(cell.value for cell in sheet[1][:6]) != HEADERS:
            raise ValueError(f"The {month} sheet has unexpected column headers.")
        return sheet
    sheet = workbook.create_sheet(month)
    header(sheet, 1, 1, HEADERS)
    for column, width in zip("ABCDEF", (15, 48, 16, 25, 35, 12)):
        sheet.column_dimensions[column].width = width
    sheet.freeze_panes = "A2"
    return sheet


def append_rows(workbook, rows):
    ledger = workbook[CATALOG]
    ledger_row = max(
        (cell.row for cell in ledger["H"] if cell.value is not None),
        default=1,
    ) + 1
    for row in rows:
        sheet = month_sheet(workbook, MONTHS[row.when.month - 1])
        index = sheet.max_row + 1
        put(sheet, index, 1, row.when.date()).number_format = "yyyy-mm-dd"
        put(sheet, index, 2, row.description)
        put(sheet, index, 3, row.amount).number_format = NUMBER_FORMAT
        put(sheet, index, 4, row.tags.main)
        put(sheet, index, 5, "\n".join(row.tags.additional) or None).alignment = Alignment(wrap_text=True)
        put(sheet, index, 6, row.currency)
        if len(row.tags.additional) > 1:
            sheet.row_dimensions[index].height = 15 * len(row.tags.additional)
        sheet.auto_filter.ref = f"A1:F{index}"
        for key in row.source_keys:
            put(ledger, ledger_row, 8, key)
            put(ledger, ledger_row, 9, sheet.title)
            put(ledger, ledger_row, 10, index)
            ledger_row += 1


def report_totals(workbook, catalog):
    totals = defaultdict(Decimal)
    main_tags, secondary_tags, currencies = set(), set(), set()
    latest = None
    for month in MONTHS:
        if month not in workbook:
            continue
        sheet = month_sheet(workbook, month)
        for row in sheet.iter_rows(min_row=2, max_col=6):
            _, _, amount, main, additional, currency = (cell.value for cell in row)
            if amount is None:
                continue
            color = catalog.colors.get(main, "")
            row[3].fill = PatternFill("solid", fgColor=color.removeprefix("#")) if color else PatternFill()
            if color:
                rgb = [int(color[i:i + 2], 16) for i in (1, 3, 5)]
                luminance = sum(channel * weight for channel, weight in zip(rgb, (.299, .587, .114)))
                row[3].font = Font(color="172842" if luminance >= 150 else "FFFFFF")
            else:
                row[3].font = Font()
            amount = Decimal(str(amount))
            latest = month
            currencies.add(currency)
            main_tags.add(main)
            totals[month, currency, "Total", None] += amount
            totals[month, currency, "Main", main] += amount
            for tag in set(lines(additional)):
                secondary_tags.add(tag)
                totals[month, currency, "Additional", tag] += amount
    return totals, sorted(main_tags, key=str.casefold), sorted(secondary_tags, key=str.casefold), sorted(currencies), latest


def new_dashboard(workbook, name, currencies, month=None):
    old = workbook[name] if name in workbook else None
    currency_cell = "E3" if month else "B3"
    prior_currency = old[currency_cell].value if old else None
    prior_month = old["B3"].value if old else None
    index = workbook.index(old) if old else (0 if month else 1)
    if old:
        workbook.remove(old)
    sheet = workbook.create_sheet(name, index)
    sheet.sheet_view.showGridLines = False
    put(sheet, 1, 1, name).font = Font(size=20, bold=True, color=NAVY)
    if month:
        put(sheet, 3, 1, "Month")
        selector(sheet, "B3", MONTHS, prior_month if prior_month in MONTHS else month, "AK")
        put(sheet, 3, 4, "Currency")
    else:
        put(sheet, 3, 1, "Currency")
    selector(sheet, currency_cell, currencies, prior_currency if prior_currency in currencies else next(iter(currencies), ""), "AH")
    for column in ("B", "E"):
        sheet.column_dimensions[column].width = 17
    sheet.column_dimensions.group("AA", "AK" if month else "AH", hidden=True)
    return sheet


def selector(sheet, address, choices, selected, helper_column):
    cell = sheet[address]
    put(sheet, cell.row, cell.column, selected)
    cell.font = Font(bold=True, color=BLUE)
    cell.fill = PatternFill("solid", fgColor="E5EEFF")
    if len(choices) > 1:
        for row, choice in enumerate(choices, 2):
            sheet[f"{helper_column}{row}"] = choice
        validation = DataValidation(
            type="list", formula1=f"${helper_column}$2:${helper_column}${len(choices) + 1}",
            showErrorMessage=True, errorTitle="Choose an option", error="Choose a value from the list.",
        )
        sheet.add_data_validation(validation)
        validation.add(cell)


def chart(sheet, title, anchor, categories, data, colors, horizontal=False):
    labels = [str(row[0].value) for row in sheet[categories]]
    reference = StrRef(
        f=f"'{sheet.title}'!{absolute_coordinate(categories)}",
        strCache=StrData(ptCount=len(labels), pt=[StrVal(idx=i, v=value) for i, value in enumerate(labels)]),
    )
    plot = BarChart()
    plot.type = "bar" if horizontal else "col"
    plot.title = title
    plot.width, plot.height = 17, (max(9, min(26, 3 + len(labels) * .6)) if horizontal else 10)
    plot.visible_cells_only = False
    plot.legend = None if len(colors) == 1 else plot.legend
    plot.add_data(data, titles_from_data=True)
    for series, color in zip(plot.series, colors):
        series.cat = AxDataSource(strRef=reference)
        if isinstance(color, list):
            for i, point_color in enumerate(color):
                point = DataPoint(idx=i)
                point.graphicalProperties.solidFill = point_color.removeprefix("#") or BLUE
                series.data_points.append(point)
        else:
            if color:
                series.graphicalProperties.solidFill = color.removeprefix("#")
    sheet.add_chart(plot, anchor)


def refresh_dashboards(workbook, catalog):
    totals, main, extra, currencies, latest = report_totals(workbook, catalog)
    monthly = new_dashboard(workbook, MONTHLY, currencies, latest or MONTHS[0])
    comparison = new_dashboard(workbook, COMPARISON, currencies)
    ids = {(kind, tag): i for i, (kind, tag) in enumerate(
        [("Total", None)] + [("Main", tag) for tag in main] + [("Additional", tag) for tag in extra], 1
    )}
    for sheet in (monthly, comparison):
        for row, ((month, currency, kind, tag), amount) in enumerate(totals.items(), 2):
            for column, value in enumerate((month, currency, ids[kind, tag], amount), 30):
                put(sheet, row, column, value)
    end = max(2, len(totals) + 1)

    def formula(month, currency, tag_id):
        return (
            f"=SUMIFS($AG$2:$AG${end},$AD$2:$AD${end},{month},"
            f"$AE$2:$AE${end},{currency},$AF$2:$AF${end},{tag_id})"
        )

    monthly["G3"] = "Total"
    monthly["H3"] = formula("$B$3", "$E$3", ids["Total", None])
    monthly["H3"].number_format = NUMBER_FORMAT
    monthly["A5"] = "Additional tags can overlap. Each assigned tag shows the full amount."
    for kind, tags, anchor, start in (
        ("Main", main, "A7", 27), ("Additional", extra, "J7", 35),
    ):
        if not tags:
            monthly[anchor] = f"No {kind.lower()} tags have been used."
            continue
        column = get_column_letter(start)
        put(monthly, 1, start + 1, "Spending")
        for i, tag in enumerate(tags, 2):
            put(monthly, i, start, tag)
            monthly.cell(i, start + 1, formula("$B$3", "$E$3", ids[kind, tag]))
        chart(
            monthly, f"Spending by {kind.lower()} tag", anchor, f"{column}2:{column}{len(tags) + 1}",
            Reference(monthly, min_col=start + 1, min_row=1, max_row=len(tags) + 1),
            [[catalog.colors.get(tag, "") for tag in tags]], horizontal=True,
        )

    comparison.column_dimensions.group("AI", get_column_letter(36 + len(main)), hidden=True)
    put(comparison, 1, 36, "Total")
    for row, month in enumerate(MONTHS, 2):
        put(comparison, row, 35, month)
        month_ref = f"$AI{row}"
        comparison.cell(row, 36, formula(month_ref, "$B$3", ids["Total", None]))
        for column, tag in enumerate(main, 37):
            put(comparison, 1, column, tag)
            comparison.cell(row, column, formula(month_ref, "$B$3", ids["Main", tag]))
    chart(comparison, "Total spending by month", "A6", "AI2:AI13",
          Reference(comparison, min_col=36, min_row=1, max_row=13), [BLUE])
    if main:
        chart(comparison, "Main categories by month", "A27", "AI2:AI13",
              Reference(comparison, min_col=37, max_col=36 + len(main), min_row=1, max_row=13),
              [catalog.colors.get(tag, "") for tag in main])


def apply_changes(target, before, after):
    for original, updated, destination in (
        (before.colors, after.colors, target.colors),
        (before.vendors, after.vendors, target.vendors),
    ):
        for key in original.keys() - updated.keys():
            destination.pop(key, None)
        for key, value in updated.items():
            if key not in original or original[key] != value:
                destination[key] = value


class ReportStore:
    def __init__(self, folder):
        self.folder = Path(folder)
        self.snapshots = self.snapshot()
        self.catalogs = {}
        self.source_keys = set()
        for year in self.snapshots:
            workbook = load_workbook(self.path(year), read_only=True, data_only=True)
            try:
                if CATALOG not in workbook:
                    raise ValueError(f"{self.path(year).name} is missing its {CATALOG} sheet.")
                sheet = workbook[CATALOG]
                self.catalogs[year] = read_catalog(sheet)
                self.source_keys.update(
                    key for (key,) in sheet.iter_rows(min_row=2, min_col=8, max_col=8, values_only=True) if key
                )
            finally:
                workbook.close()

    def path(self, year):
        return self.folder / f"spending-{year}.xlsx"

    def snapshot(self):
        result = {}
        for path in self.folder.glob("spending-*.xlsx"):
            match = re.fullmatch(r"spending-(\d{4})\.xlsx", path.name)
            if match:
                stat = path.stat()
                result[int(match[1])] = (stat.st_size, stat.st_mtime_ns)
        return result

    def catalog_for(self, year, catalogs=None):
        catalogs = self.catalogs if catalogs is None else catalogs
        eligible = [candidate for candidate in catalogs if candidate <= year]
        return catalogs[max(eligible)].copy() if eligible else Catalog()

    @contextmanager
    def writer(self):
        lock = self.folder / ".spending-write-lock"
        try:
            lock.mkdir()
        except FileExistsError as error:
            raise ValueError("Another instance is saving reports in this folder.") from error
        try:
            if self.snapshot() != self.snapshots:
                raise ValueError("The reports changed during this session. Reopen the import to read the latest workbook.")
            yield
        finally:
            lock.rmdir()

    def save(self, rows, before, after, *, catalog_year=None, vendor_changes=None):
        by_year = defaultdict(list)
        for row in rows:
            saved = [key in self.source_keys for key in row.source_keys]
            if not all(saved):
                if any(saved):
                    raise ValueError("Some items in this split are already saved. Reopen the import.")
                by_year[row.when.year].append(row)
        if catalog_year is not None:
            by_year.setdefault(catalog_year, [])
        if not by_year:
            return

        prepared = []
        catalogs = self.catalogs.copy()
        vendor_changes = vendor_changes or {}
        with self.writer():
            try:
                for year, year_rows in sorted(by_year.items()):
                    path = self.path(year)
                    catalog = self.catalog_for(year, catalogs)
                    apply_changes(catalog, before, after)
                    for vendor, rule in vendor_changes.get(year, {}).items():
                        if rule is None:
                            catalog.vendors.pop(vendor, None)
                        else:
                            catalog.vendors[vendor] = rule
                    catalogs[year] = catalog
                    for row in year_rows:
                        for tag in (row.tags.main, *row.tags.additional):
                            catalog.colors.setdefault(tag, after.colors.get(tag, ""))
                    if year in self.snapshots:
                        workbook = load_workbook(path)
                    else:
                        workbook = Workbook()
                        workbook.active.title = CATALOG
                    with tempfile.NamedTemporaryFile(dir=self.folder, suffix=".xlsx", delete=False) as temp:
                        temporary = Path(temp.name)
                    prepared.append((temporary, path, year, catalog, year_rows))
                    try:
                        write_catalog(workbook[CATALOG], catalog)
                        append_rows(workbook, year_rows)
                        refresh_dashboards(workbook, catalog)
                        workbook.active = workbook[MONTHLY]
                        workbook.save(temporary)
                    finally:
                        workbook.close()
                for temporary, path, year, catalog, year_rows in prepared:
                    if self.snapshot() != self.snapshots:
                        raise ValueError("The reports changed while saving. Reopen the import to read the latest workbook.")
                    os.replace(temporary, path)
                    stat = path.stat()
                    self.snapshots[year] = (stat.st_size, stat.st_mtime_ns)
                    self.catalogs[year] = catalog
                    self.source_keys.update(key for row in year_rows for key in row.source_keys)
            finally:
                for temporary, *_ in prepared:
                    temporary.unlink(missing_ok=True)
