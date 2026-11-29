"""Read and update the yearly Excel workbooks."""

from calendar import month_name
from collections import defaultdict
from contextlib import contextmanager
import os
from pathlib import Path
import re
import tempfile
from textwrap import wrap

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.data_source import AxDataSource, StrData, StrRef, StrVal
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.drawing.line import LineProperties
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
TEAL = "086C64"
TINT = "E7F4F0"
STRIPE = "F2F6F8"
MUTED = "455B6B"
CHART_COLORS = (TEAL, "4D68B2", "B36435", "864980", "427A91", "817329", "B84D69", "537648")
DASHBOARD_FORMAT = '#,##0.00;[Red](#,##0.00);"–"'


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


def ledger_entries(workbook):
    ledger = workbook[CATALOG]
    for index, (key, month) in enumerate(
        ledger.iter_rows(min_row=2, min_col=8, max_col=9, values_only=True), 2,
    ):
        if key:
            yield index, key, month


def prune_deleted_months(workbook):
    ledger = workbook[CATALOG]
    for index, _, month in ledger_entries(workbook):
        if month not in workbook:
            for column in (8, 9, 10):
                put(ledger, index, column, None)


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


def report_categories(workbook, catalog):
    main_tags, secondary_tags, currencies = set(), set(), set()
    latest = None
    for month in MONTHS:
        if month not in workbook:
            continue
        sheet = month_sheet(workbook, month)
        header(sheet, 1, 7, ("Month Total",))
        sheet.column_dimensions["G"].width = 19
        month_currencies = set()
        for row in sheet.iter_rows(min_row=2, max_col=6):
            _, _, amount, main, additional, currency = (cell.value for cell in row)
            row_number = row[0].row
            total_cell = sheet.cell(row_number, 7)
            if total_cell.value is not None:
                total_cell.value = None
                total_cell.fill = PatternFill()
            if amount is None:
                continue
            if currency not in month_currencies:
                total_cell.value = f"=SUMIF($F:$F,F{row_number},$C:$C)"
                total_cell.number_format = NUMBER_FORMAT
                total_cell.font = Font(bold=True, color=NAVY)
                total_cell.fill = PatternFill("solid", fgColor="E7F4F0")
                month_currencies.add(currency)
            color = catalog.colors.get(main, "")
            row[3].fill = PatternFill("solid", fgColor=color.removeprefix("#")) if color else PatternFill()
            if color:
                rgb = [int(color[i:i + 2], 16) for i in (1, 3, 5)]
                luminance = sum(channel * weight for channel, weight in zip(rgb, (.299, .587, .114)))
                row[3].font = Font(color="172842" if luminance >= 150 else "FFFFFF")
            else:
                row[3].font = Font()
            latest = month
            currencies.add(currency)
            main_tags.add(main)
            secondary_tags.update(lines(additional))
    return sorted(main_tags - {None}, key=str.casefold), sorted(secondary_tags, key=str.casefold), sorted(currencies), latest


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
    sheet.sheet_view.zoomScale = 85
    sheet.sheet_properties.tabColor = TEAL
    sheet.freeze_panes = "A5"
    sheet.sheet_format.defaultRowHeight = 20
    for column in range(1, 18):
        sheet.column_dimensions[get_column_letter(column)].width = 12
    sheet.row_dimensions[1].height = 36
    sheet.row_dimensions[2].height = 10
    sheet.row_dimensions[3].height = 29
    sheet.row_dimensions[4].height = 9
    dashboard_cell(sheet, 1, 1, 17, name, background=NAVY, foreground="FFFFFF", size=22, bold=True, indent=1)
    if month:
        dashboard_cell(sheet, 3, 1, 1, "Month", bold=True)
        selector(sheet, "B3", MONTHS, prior_month if prior_month in MONTHS else month, "AK")
        dashboard_cell(sheet, 3, 4, 4, "Currency", bold=True)
    else:
        dashboard_cell(sheet, 3, 1, 1, "Currency", bold=True)
    selector(sheet, currency_cell, currencies, prior_currency if prior_currency in currencies else next(iter(currencies), ""), "AH")
    sheet.column_dimensions.group("AA", "AK" if month else "AH", hidden=True)
    return sheet


def dashboard_cell(sheet, row, first, last, value, *, background=None, foreground=NAVY,
                   size=11, bold=False, indent=0, numeric=False):
    if first != last:
        sheet.merge_cells(start_row=row, start_column=first, end_row=row, end_column=last)
    cell = put(sheet, row, first, value)
    if numeric:
        cell.value = value
        cell.number_format = DASHBOARD_FORMAT
    cell.font = Font(name="Calibri", size=size, bold=bold, color=foreground)
    cell.alignment = Alignment(horizontal="right" if numeric else "left", vertical="center",
                               indent=indent, wrap_text=not numeric)
    if background:
        fill = PatternFill("solid", fgColor=background)
        for column in range(first, last + 1):
            sheet.cell(row, column).fill = fill
    return cell


def section_heading(sheet, row, first, last, text):
    sheet.row_dimensions[row].height = 25
    dashboard_cell(sheet, row, first, last, text, background=NAVY, foreground="FFFFFF", bold=True, indent=1)


def legend_key(sheet, row, column, color, background):
    cell = dashboard_cell(sheet, row, column, column, "●", background=background,
                          foreground=color, size=13)
    cell.alignment = Alignment(horizontal="center", vertical="center")


def selector(sheet, address, choices, selected, helper_column):
    cell = sheet[address]
    dashboard_cell(sheet, cell.row, cell.column, cell.column, selected, background=TINT, foreground=TEAL, bold=True)
    if len(choices) > 1:
        for row, choice in enumerate(choices, 2):
            sheet[f"{helper_column}{row}"] = choice
        validation = DataValidation(
            type="list", formula1=f"${helper_column}$2:${helper_column}${len(choices) + 1}",
            showErrorMessage=True, errorTitle="Choose an option", error="Choose a value from the list.",
        )
        sheet.add_data_validation(validation)
        validation.add(cell)


def chart(sheet, bounds, categories, data, colors, *, horizontal=False, stacked=False):
    labels = [str(row[0].value) for row in sheet[categories]]
    reference = StrRef(
        f=f"'{sheet.title}'!{absolute_coordinate(categories)}",
        strCache=StrData(ptCount=len(labels), pt=[StrVal(idx=i, v=value) for i, value in enumerate(labels)]),
    )
    plot = BarChart()
    plot.type = "bar" if horizontal else "col"
    plot.style = 10
    plot.visible_cells_only = False
    plot.legend = None
    if stacked:
        plot.grouping = "stacked"
        plot.overlap = 100
    plot.gapWidth = 65 if horizontal else 80
    plot.y_axis.numFmt = '#,##0.##'
    plot.x_axis.tickLblPos = "low"
    plot.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="DFE8EA"))
    if horizontal:
        plot.x_axis.scaling.orientation = "maxMin"
        plot.y_axis.crosses = "max"
        plot.dLbls = DataLabelList(
            showVal=True, dLblPos="outEnd", numFmt='#,##0.00;(#,##0.00);""',
        )
    plot.add_data(data, titles_from_data=True)
    for series, color in zip(plot.series, colors):
        series.cat = AxDataSource(strRef=reference)
        if isinstance(color, list):
            for i, point_color in enumerate(color):
                point = DataPoint(idx=i)
                point.graphicalProperties.solidFill = point_color.removeprefix("#") or TEAL
                point.graphicalProperties.line.noFill = True
                series.data_points.append(point)
        else:
            series.graphicalProperties.solidFill = color.removeprefix("#") or TEAL
            series.graphicalProperties.line.noFill = True
    first_row, first_col, last_row, last_col = bounds
    plot.anchor = TwoCellAnchor(
        _from=AnchorMarker(row=first_row - 1, col=first_col - 1),
        to=AnchorMarker(row=last_row - 1, col=last_col - 1),
    )
    sheet.add_chart(plot)


def live_spending(month, currency, tag=None, *, additional=False):
    def column(letter):
        return f"""INDIRECT("'"&{month}&"'!${letter}:${letter}")"""

    base = f"{column('C')},{column('F')},{currency}"
    if tag is None:
        return f"=IFERROR(SUMIFS({base}),0)"

    escaped = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({tag},"~","~~"),"*","~*"),"?","~?")'
    if not additional:
        return f'=IFERROR(SUMIFS({base},{column("D")},"="&{escaped}),0)'

    tags = column("E")
    first = f'{escaped}&CHAR(10)&"*"'
    last = f'"*"&CHAR(10)&{escaped}'
    middle = f'{last}&CHAR(10)&"*"'
    # The exclusions count a row once even if a manual edit repeats the same tag.
    return (
        f'=IFERROR(SUMIFS({base},{tags},"="&{escaped})'
        f'+SUMIFS({base},{tags},"="&{first})'
        f'+SUMIFS({base},{tags},"="&{last},{tags},"<>"&{first})'
        f'+SUMIFS({base},{tags},"="&{middle},{tags},"<>"&{first},{tags},"<>"&{last}),0)'
    )


def refresh_dashboards(workbook, catalog):
    main, extra, currencies, latest = report_categories(workbook, catalog)
    tags = dict.fromkeys([*main, *extra])
    colors = {
        tag: (catalog.colors.get(tag) or CHART_COLORS[i % len(CHART_COLORS)]).removeprefix("#")
        for i, tag in enumerate(tags)
    }
    monthly = new_dashboard(workbook, MONTHLY, currencies, latest or MONTHS[0])
    comparison = new_dashboard(workbook, COMPARISON, currencies)
    dashboard_cell(monthly, 3, 7, 8, "Monthly total", background=TINT, foreground=TEAL, bold=True, indent=1)
    dashboard_cell(monthly, 3, 9, 11, live_spending("$B$3", "$E$3"),
                   background=TINT, foreground=TEAL, size=16, bold=True, indent=1, numeric=True)
    dashboard_cell(monthly, 5, 1, 17, "Additional tags can overlap. Each assigned tag shows the full amount.",
                   foreground=MUTED)
    monthly_end = max(24, min(46, 9 + max(len(main), len(extra))))
    for kind, tags, first, start in (
        ("Main", main, 1, 27), ("Additional", extra, 10, 35),
    ):
        section_heading(monthly, 6, first, first + 7, f"{kind} categories")
        if not tags:
            dashboard_cell(monthly, 7, first, first + 7, f"No {kind.lower()} tags have been used.", foreground=MUTED, indent=1)
            continue
        column = get_column_letter(start)
        put(monthly, 1, start + 1, "Spending")
        table_row = monthly_end + 2
        section_heading(monthly, table_row - 1, first, first + 7, f"{kind} category breakdown")
        dashboard_cell(monthly, table_row, first, first, "Color key", background=TINT, bold=True, indent=1)
        dashboard_cell(monthly, table_row, first + 1, first + 5, "Category", background=TINT, bold=True, indent=1)
        dashboard_cell(monthly, table_row, first + 6, first + 7, "Amount", background=TINT, bold=True, indent=1)
        for i, tag in enumerate(tags, 2):
            put(monthly, i, start, tag)
            monthly.cell(i, start + 1, live_spending(
                "$B$3", "$E$3", f"{column}{i}", additional=kind == "Additional",
            ))
            row = table_row + i - 1
            background = STRIPE if i % 2 == 0 else "FFFFFF"
            height = 16 * len(wrap(tag, width=52))
            if height > (monthly.row_dimensions[row].height or 20):
                monthly.row_dimensions[row].height = height
            legend_key(monthly, row, first, colors[tag], background)
            dashboard_cell(monthly, row, first + 1, first + 5, tag, background=background, indent=1)
            dashboard_cell(monthly, row, first + 6, first + 7, f"={get_column_letter(start + 1)}{i}",
                           background=background, numeric=True, indent=1)
        chart(
            monthly, (8, first, monthly_end, first + 8), f"{column}2:{column}{len(tags) + 1}",
            Reference(monthly, min_col=start + 1, min_row=1, max_row=len(tags) + 1),
            [[colors[tag] for tag in tags]], horizontal=True,
        )

    comparison.column_dimensions.group("AI", get_column_letter(36 + len(main)), hidden=True)
    put(comparison, 1, 36, "Total")
    for row, month in enumerate(MONTHS, 2):
        put(comparison, row, 29, month[:3])
        put(comparison, row, 35, month)
        month_ref = f"$AI{row}"
        comparison.cell(row, 36, live_spending(month_ref, "$B$3"))
        for column, tag in enumerate(main, 37):
            put(comparison, 1, column, tag)
            comparison.cell(row, column, live_spending(month_ref, "$B$3", f"{get_column_letter(column)}$1"))
    comparison_end = 25 + min(7, len(main) // 6)
    section_heading(comparison, 6, 1, 8, "Total spending by month")
    section_heading(comparison, 6, 10, 17, "Main categories by month")
    chart(comparison, (8, 1, comparison_end, 9), "AC2:AC13",
          Reference(comparison, min_col=36, min_row=1, max_row=13), [TEAL])
    if main:
        chart(comparison, (8, 10, comparison_end, 18), "AC2:AC13",
              Reference(comparison, min_col=37, max_col=36 + len(main), min_row=1, max_row=13),
              [colors[tag] for tag in main],
              stacked=True)
    else:
        dashboard_cell(comparison, 7, 10, 17, "No main tags have been used.", foreground=MUTED, indent=1)
    dashboard_cell(comparison, 3, 7, 8, "Year total", background=TINT, foreground=TEAL, bold=True, indent=1)
    dashboard_cell(comparison, 3, 9, 11, "=SUM(AJ2:AJ13)", background=TINT, foreground=TEAL,
                   size=16, bold=True, indent=1, numeric=True)
    comparison_table(comparison, comparison_end + 1, main, colors)


def comparison_table(sheet, header_row, tags, colors):
    section_heading(sheet, header_row, 1, 17, "Spending breakdown")
    row = header_row + 1
    dashboard_cell(sheet, row, 1, 1, "Color key", background=TINT, bold=True, indent=1)
    dashboard_cell(sheet, row, 2, 3, "Category", background=TINT, bold=True, indent=1)
    for column, month in enumerate(MONTHS, 4):
        dashboard_cell(sheet, row, column, column, month[:3], background=TINT, bold=True, indent=1)
    dashboard_cell(sheet, row, 16, 17, "Year total", background=TINT, bold=True, indent=1)
    for i, tag in enumerate(["All spending", *tags]):
        row = header_row + 2 + i
        source_column = get_column_letter(36 + i)
        background = TINT if not i else (STRIPE if i % 2 else "FFFFFF")
        height = 16 * len(wrap(tag, width=20))
        if height > 20:
            sheet.row_dimensions[row].height = height
        legend_key(sheet, row, 1, TEAL if i == 0 else colors[tag], background)
        dashboard_cell(sheet, row, 2, 3, tag, background=background, bold=not i, indent=1)
        for month, column in enumerate(range(4, 16), 2):
            dashboard_cell(sheet, row, column, column, f"={source_column}{month}",
                           background=background, bold=not i, numeric=True)
        dashboard_cell(sheet, row, 16, 17, f"=SUM({source_column}2:{source_column}13)",
                       background=background, bold=True, numeric=True, indent=1)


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


def yearly_reports(folder):
    reports = {}
    for path in sorted(folder.glob("spending-*.xlsx")):
        match = re.fullmatch(r"spending-(\d{4})\.xlsx", path.name)
        if match and path.is_file():
            reports[int(match[1])] = path
    return reports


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
                self.source_keys.update(key for _, key, month in ledger_entries(workbook) if month in workbook)
            finally:
                workbook.close()

    def path(self, year):
        return self.folder / f"spending-{year}.xlsx"

    def snapshot(self):
        result = {}
        for year, path in yearly_reports(self.folder).items():
            stat = path.stat()
            result[year] = (stat.st_size, stat.st_mtime_ns)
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
                        prune_deleted_months(workbook)
                        append_rows(workbook, year_rows)
                        refresh_dashboards(workbook, catalog)
                        workbook.calculation.calcMode = "auto"
                        workbook.calculation.fullCalcOnLoad = True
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
