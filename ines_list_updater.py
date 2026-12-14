"""
INES List Updater

Verarbeitet Excel-Exporte aus `input/angehoerige` und `input/faelle` anhand der
Mapping-Tabellen in `conversion_tables/conversionmapping.xlsx`, speichert die
aktualisierten Dateien im Ordner `output` und erstellt ein detailliertes Log.
"""

from __future__ import annotations

import argparse
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_ANGEHOERIGE_DIR = BASE_DIR / "input" / "angehoerige"
DEFAULT_FAELLE_DIR = BASE_DIR / "input" / "faelle"
DEFAULT_MAPPING_FILE = BASE_DIR / "conversion_tables" / "conversionmapping.xlsx"
DEFAULT_OUTPUT_DIR = BASE_DIR / "output"


@dataclass
class MappingTable:
    sheet_name: str
    source_column: str
    target_column: str
    valid_mappings: dict[str, Any] = field(default_factory=dict)
    empty_target_keys: set[str] = field(default_factory=set)

    def lookup(self, raw_value: Any) -> tuple[bool, Any, str]:
        """Sucht ein Mapping für `raw_value`.

        Returns:
            (found, target_value, reason_if_not_found)
        """
        key = str(raw_value)
        stripped = key.strip()

        if key in self.valid_mappings:
            return True, self.valid_mappings[key], ""
        if stripped in self.valid_mappings:
            return True, self.valid_mappings[stripped], ""

        if key in self.empty_target_keys or stripped in self.empty_target_keys:
            return False, raw_value, "Zielwert in Mapping-Tabelle leer"

        return False, raw_value, "Wert nicht in Mapping-Tabelle vorhanden"


@dataclass
class ColumnReplaceStats:
    column_name: str
    mapping_sheet: str
    target_column: str
    total_rows: int = 0
    replaced_total: int = 0
    value_changed: int = 0
    value_unchanged: int = 0
    empty_skipped: int = 0
    unmapped_count: int = 0
    replacement_breakdown: Counter[tuple[str, str]] = field(default_factory=Counter)
    unmapped_counts: Counter[tuple[str, str]] = field(default_factory=Counter)
    unmapped_rows: dict[str, list[tuple[int, Any]]] = field(
        default_factory=lambda: defaultdict(list)
    )


@dataclass
class FileProcessResult:
    category: str
    input_path: Path
    output_path: Path
    sheet_name: str
    processed_rows: int
    cleared_columns: dict[str, int] = field(default_factory=dict)
    replace_stats: list[ColumnReplaceStats] = field(default_factory=list)


def find_xlsx_files(folder: Path) -> list[Path]:
    """Findet alle .xlsx-Dateien im Ordner (ignoriert temporäre Excel-Lockdateien ~$)."""
    if not folder.exists():
        raise FileNotFoundError(f"Eingabeordner nicht gefunden: {folder}")
    files = sorted(
        p
        for p in folder.iterdir()
        if p.is_file()
        and p.suffix.lower() == ".xlsx"
        and not p.name.startswith("~$")
    )
    if not files:
        raise FileNotFoundError(f"Keine .xlsx-Datei gefunden in: {folder}")
    return files


def find_header_col(
    headers: list[Any], candidates: list[str], context: str
) -> tuple[int, str]:
    """Findet den 1-basierten Spaltenindex anhand möglicher Spaltennamen."""
    normalized_headers: list[tuple[int, str]] = []
    for idx, val in enumerate(headers, start=1):
        if val is not None:
            normalized_headers.append((idx, str(val).strip()))

    # 1. Exakter Treffer
    for candidate in candidates:
        for idx, name in normalized_headers:
            if name == candidate:
                return idx, name

    # 2. Case-insensitiver Treffer
    lower_candidates = [c.lower() for c in candidates]
    for candidate in lower_candidates:
        for idx, name in normalized_headers:
            if name.lower() == candidate:
                return idx, name

    raise KeyError(
        f"Spalte {candidates!r} nicht gefunden in {context}. "
        f"Vorhandene Spalten: {[name for _, name in normalized_headers]}"
    )


def find_optional_header_col(headers: list[Any], candidates: list[str]) -> int | None:
    try:
        idx, _ = find_header_col(headers, candidates, context="")
        return idx
    except KeyError:
        return None


def is_empty_value(val: Any) -> bool:
    return val is None or (isinstance(val, str) and val.strip() == "")


def load_mapping(
    mapping_file: Path, sheet_name: str, source_col: str, target_col: str
) -> MappingTable:
    """Lädt eine Mapping-Tabelle aus conversionmapping.xlsx."""
    if not mapping_file.exists():
        raise FileNotFoundError(f"Mapping-Datei nicht gefunden: {mapping_file}")

    wb = openpyxl.load_workbook(mapping_file, read_only=True, data_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            raise KeyError(
                f"Sheet {sheet_name!r} nicht in {mapping_file} gefunden. "
                f"Vorhandene Sheets: {wb.sheetnames}"
            )
        ws = wb[sheet_name]
        rows = ws.iter_rows(values_only=True)
        try:
            header_row = list(next(rows))
        except StopIteration:
            raise ValueError(f"Sheet {sheet_name!r} in {mapping_file} ist leer.")

        src_idx, _ = find_header_col(
            header_row, [source_col], f"{mapping_file.name} -> {sheet_name}"
        )
        tgt_idx, _ = find_header_col(
            header_row, [target_col], f"{mapping_file.name} -> {sheet_name}"
        )

        table = MappingTable(
            sheet_name=sheet_name,
            source_column=source_col,
            target_column=target_col,
        )

        for row in rows:
            src_val = row[src_idx - 1] if src_idx - 1 < len(row) else None
            tgt_val = row[tgt_idx - 1] if tgt_idx - 1 < len(row) else None

            if is_empty_value(src_val):
                continue

            src_key = str(src_val).strip()
            if is_empty_value(tgt_val):
                table.empty_target_keys.add(src_key)
            else:
                target_clean = tgt_val.strip() if isinstance(tgt_val, str) else tgt_val
                table.valid_mappings[src_key] = target_clean
                table.empty_target_keys.discard(src_key)

        return table
    finally:
        wb.close()


def row_is_completely_empty(ws: openpyxl.worksheet.worksheet.Worksheet, row_idx: int, max_col: int) -> bool:
    for col_idx in range(1, max_col + 1):
        if not is_empty_value(ws.cell(row=row_idx, column=col_idx).value):
            return False
    return True


def apply_mapping_to_cell(
    cell: openpyxl.cell.cell.Cell,
    mapping: MappingTable,
    stats: ColumnReplaceStats,
    row_idx: int,
    fallnummer: Any,
) -> None:
    stats.total_rows += 1
    raw_val = cell.value

    if is_empty_value(raw_val):
        stats.empty_skipped += 1
        return

    found, target_val, reason = mapping.lookup(raw_val)
    if found:
        old_str = str(raw_val)
        new_str = str(target_val)
        cell.value = target_val
        stats.replaced_total += 1
        if old_str != new_str:
            stats.value_changed += 1
        else:
            stats.value_unchanged += 1
        stats.replacement_breakdown[(old_str, new_str)] += 1
    else:
        val_str = str(raw_val)
        stats.unmapped_count += 1
        stats.unmapped_counts[(val_str, reason)] += 1
        stats.unmapped_rows[val_str].append((row_idx, fallnummer))


def process_angehoerige(
    input_path: Path,
    output_dir: Path,
    verwandschaft_mapping: MappingTable,
) -> FileProcessResult:
    wb = openpyxl.load_workbook(input_path)
    try:
        ws = wb.active
        max_col = ws.max_column
        headers = [ws.cell(row=1, column=c).value for c in range(1, max_col + 1)]

        verw_col, verw_col_name = find_header_col(
            headers,
            ["VERWANDTSCHAFT", "VERWANTSCHAFT"],
            f"{input_path.name} -> {ws.title}",
        )
        fall_col = find_optional_header_col(headers, ["FALLNUMMER"])

        stats = ColumnReplaceStats(
            column_name=verw_col_name,
            mapping_sheet=verwandschaft_mapping.sheet_name,
            target_column=verwandschaft_mapping.target_column,
        )

        processed_rows = 0
        for row_idx in range(2, ws.max_row + 1):
            if row_is_completely_empty(ws, row_idx, max_col):
                continue
            processed_rows += 1
            fallnummer = ws.cell(row=row_idx, column=fall_col).value if fall_col else None
            cell = ws.cell(row=row_idx, column=verw_col)
            apply_mapping_to_cell(cell, verwandschaft_mapping, stats, row_idx, fallnummer)

        output_dir.mkdir(parents=True, exist_ok=True)
        output_path = output_dir / input_path.name
        wb.save(output_path)

        return FileProcessResult(
            category="Angehörige",
            input_path=input_path,
            output_path=output_path,
            sheet_name=ws.title,
            processed_rows=processed_rows,
            replace_stats=[stats],
        )
    finally:
        wb.close()


def process_faelle(
    input_path: Path,
    output_dir: Path,
    abteilung_mapping: MappingTable,
    stockwerk_mapping: MappingTable,
) -> FileProcessResult:
    wb = openpyxl.load_workbook(input_path)
    try:
        ws = wb.active
        max_col = ws.max_column
        headers = [ws.cell(row=1, column=c).value for c in range(1, max_col + 1)]

        ctx = f"{input_path.name} -> {ws.title}"
        station_col, station_name = find_header_col(headers, ["STATION"], ctx)
        abteilung_col, abteilung_name = find_header_col(headers, ["ABTEILUNG"], ctx)
        abt_key_col, abt_key_name = find_header_col(headers, ["ABTEILUNGKEY"], ctx)
        stk_key_col, stk_key_name = find_header_col(headers, ["STATIONKEY"], ctx)
        fall_col = find_optional_header_col(headers, ["FALLNUMMER"])

        abt_stats = ColumnReplaceStats(
            column_name=abt_key_name,
            mapping_sheet=abteilung_mapping.sheet_name,
            target_column=abteilung_mapping.target_column,
        )
        stk_stats = ColumnReplaceStats(
            column_name=stk_key_name,
            mapping_sheet=stockwerk_mapping.sheet_name,
            target_column=stockwerk_mapping.target_column,
        )

        cleared_station = 0
        cleared_abteilung = 0
        processed_rows = 0

        for row_idx in range(2, ws.max_row + 1):
            if row_is_completely_empty(ws, row_idx, max_col):
                continue
            processed_rows += 1
            fallnummer = ws.cell(row=row_idx, column=fall_col).value if fall_col else None

            # Schritt 5: STATION und ABTEILUNG leeren
            station_cell = ws.cell(row=row_idx, column=station_col)
            if not is_empty_value(station_cell.value):
                cleared_station += 1
            station_cell.value = None

            abteilung_cell = ws.cell(row=row_idx, column=abteilung_col)
            if not is_empty_value(abteilung_cell.value):
                cleared_abteilung += 1
            abteilung_cell.value = None

            # Schritt 6: ABTEILUNGKEY ersetzen
            apply_mapping_to_cell(
                ws.cell(row=row_idx, column=abt_key_col),
                abteilung_mapping,
                abt_stats,
                row_idx,
                fallnummer,
            )

            # Schritt 7: STATIONKEY ersetzen
            apply_mapping_to_cell(
                ws.cell(row=row_idx, column=stk_key_col),
                stockwerk_mapping,
                stk_stats,
                row_idx,
                fallnummer,
            )

        output_dir.mkdir(parents=True, exist_ok=True)
        output_path = output_dir / input_path.name
        wb.save(output_path)

        return FileProcessResult(
            category="Fälle",
            input_path=input_path,
            output_path=output_path,
            sheet_name=ws.title,
            processed_rows=processed_rows,
            cleared_columns={
                station_name: cleared_station,
                abteilung_name: cleared_abteilung,
            },
            replace_stats=[abt_stats, stk_stats],
        )
    finally:
        wb.close()


def format_report(
    run_time: datetime,
    mapping_file: Path,
    results: list[FileProcessResult],
    include_row_details: bool = True,
) -> str:
    lines: list[str] = []
    sep = "=" * 78
    subsep = "-" * 78

    total_replaced = sum(
        s.replaced_total for r in results for s in r.replace_stats
    )
    total_changed = sum(
        s.value_changed for r in results for s in r.replace_stats
    )
    total_unchanged = sum(
        s.value_unchanged for r in results for s in r.replace_stats
    )
    total_unmapped = sum(
        s.unmapped_count for r in results for s in r.replace_stats
    )

    lines.append(sep)
    lines.append("INES LIST UPDATER - VERARBEITUNGSLOG")
    lines.append(sep)
    lines.append(f"Zeitpunkt:     {run_time.strftime('%Y-%m-%d %H:%M:%S')}")
    lines.append(f"Mapping-Datei: {mapping_file}")
    lines.append("")
    lines.append("GESAMTÜBERSICHT")
    lines.append(subsep)
    lines.append(f"Verarbeitete Dateien:              {len(results)}")
    lines.append(f"Ersetzungen gesamt (gemappt):      {total_replaced}")
    lines.append(f"  - davon Wert effektiv geändert:  {total_changed}")
    lines.append(f"  - davon Quellwert = Zielwert:    {total_unchanged}")
    lines.append(f"Nicht ersetzt (kein Mapping):      {total_unmapped}")
    lines.append("")

    for res in results:
        lines.append(sep)
        lines.append(f"[{res.category}] {res.input_path.name}")
        lines.append(sep)
        lines.append(f"Eingabe:            {res.input_path}")
        lines.append(f"Ausgabe:            {res.output_path}")
        lines.append(f"Arbeitsblatt:       {res.sheet_name}")
        lines.append(f"Datenzeilen gesamt: {res.processed_rows}")

        if res.cleared_columns:
            lines.append("")
            lines.append("Geleerte Spalten:")
            for col_name, count in res.cleared_columns.items():
                lines.append(f"  - {col_name}: {count} nicht-leere Zellen geleert")

        for st in res.replace_stats:
            lines.append("")
            lines.append(
                f"Spalte '{st.column_name}' "
                f"(Mapping: Sheet '{st.mapping_sheet}' -> '{st.target_column}')"
            )
            lines.append(subsep)
            lines.append(f"  Ersetzungen gesamt (gemappt):     {st.replaced_total}")
            lines.append(f"    - Wert effektiv geändert:       {st.value_changed}")
            lines.append(f"    - Wert unverändert (gleich):    {st.value_unchanged}")
            lines.append(f"  Leere Zellen übersprungen:        {st.empty_skipped}")
            lines.append(f"  Nicht ersetzt (kein Mapping):     {st.unmapped_count}")

            if st.replacement_breakdown:
                lines.append("")
                lines.append("  Aufschlüsselung der Ersetzungen:")
                for (old_v, new_v), cnt in st.replacement_breakdown.most_common():
                    marker = "" if old_v != new_v else " (unverändert)"
                    lines.append(f"    {old_v!r} -> {new_v!r}: {cnt}x{marker}")

            if st.unmapped_counts:
                lines.append("")
                lines.append("  NICHT ERSETZT (kein Mapping gefunden - Originalwert beibehalten):")
                for (val, reason), cnt in st.unmapped_counts.most_common():
                    lines.append(f"    - {val!r}: {cnt}x  [{reason}]")

                if include_row_details:
                    lines.append("")
                    lines.append("  Betroffene Zeilen ohne Mapping:")
                    for (val, _reason), _cnt in st.unmapped_counts.most_common():
                        entries = st.unmapped_rows[val]
                        formatted_entries = [
                            f"Zeile {r} (Fall {f})" if f is not None else f"Zeile {r}"
                            for r, f in entries
                        ]
                        lines.append(
                            f"    {val!r} ({len(entries)}x): "
                            + ", ".join(formatted_entries)
                        )
            else:
                lines.append("  Alle nicht-leeren Werte konnten erfolgreich gemappt werden.")

        lines.append("")

    return "\n".join(lines)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Aktualisiert INES-Excel-Listen anhand von conversionmapping.xlsx."
    )
    parser.add_argument(
        "--angehoerige-dir",
        type=Path,
        default=DEFAULT_ANGEHOERIGE_DIR,
        help="Ordner mit Angehörigen-xlsx-Datei(en)",
    )
    parser.add_argument(
        "--faelle-dir",
        type=Path,
        default=DEFAULT_FAELLE_DIR,
        help="Ordner mit Fälle-xlsx-Datei(en)",
    )
    parser.add_argument(
        "--mapping-file",
        type=Path,
        default=DEFAULT_MAPPING_FILE,
        help="Pfad zu conversionmapping.xlsx",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=DEFAULT_OUTPUT_DIR,
        help="Ausgabeordner für geänderte Excel-Dateien und Log",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    run_time = datetime.now()

    print("Lade Mapping-Tabellen...")
    verwandschaft_mapping = load_mapping(
        args.mapping_file,
        sheet_name="Mapping Verwandschaft",
        source_col="Ines_Verwandschaft",
        target_col="Opale_Verwandschaft",
    )
    abteilung_mapping = load_mapping(
        args.mapping_file,
        sheet_name="Mapping Abteilung",
        source_col="Ines_Abteilung",
        target_col="SAP_Abteilung",
    )
    stockwerk_mapping = load_mapping(
        args.mapping_file,
        sheet_name="Mapping Stockwerk",
        source_col="Ines_Station",
        target_col="SAP_Stockwerk",
    )

    results: list[FileProcessResult] = []

    angehoerige_files = find_xlsx_files(args.angehoerige_dir)
    for file_path in angehoerige_files:
        print(f"Verarbeite Angehörige: {file_path.name} ...")
        results.append(
            process_angehoerige(file_path, args.output_dir, verwandschaft_mapping)
        )

    faelle_files = find_xlsx_files(args.faelle_dir)
    for file_path in faelle_files:
        print(f"Verarbeite Fälle:      {file_path.name} ...")
        results.append(
            process_faelle(
                file_path, args.output_dir, abteilung_mapping, stockwerk_mapping
            )
        )

    full_report = format_report(
        run_time, args.mapping_file, results, include_row_details=True
    )
    console_summary = format_report(
        run_time, args.mapping_file, results, include_row_details=False
    )

    args.output_dir.mkdir(parents=True, exist_ok=True)
    log_filename = f"update_log_{run_time.strftime('%Y%m%d_%H%M%S')}.txt"
    log_path = args.output_dir / log_filename
    log_path.write_text(full_report, encoding="utf-8")

    print()
    print(console_summary)
    print(f"Vollständiges Log (inkl. Zeilennummern) gespeichert unter:\n  {log_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
