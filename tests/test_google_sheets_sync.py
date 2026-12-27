import re
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook
from selenium.common.exceptions import StaleElementReferenceException

import planilha_linehaul
from planilha_linehaul import (
    HISTORY_EVENT_COLUMN,
    HISTORY_EVENT_HEADER,
    HISTORY_TIME_COLUMN,
    HISTORY_TIME_HEADER,
    NoDataAvailableError,
    _save_collection_if_available,
    _replace_google_sheet,
    _replace_hapi_snapshot,
    _read_trip_workbook,
    _extract_current_table_data,
    _compare_site_snapshot,
    _sync_finished_google_sheet,
    _update_finished_drivers,
)


class FakeWorksheet:
    def __init__(self, values=None):
        self.values = values or []
        self.row_count = 1
        self.col_count = 1
        self.updated_ranges = []
        self.updated_options = []

    def get_all_values(self):
        return self.values

    def resize(self, rows=None, cols=None):
        if rows is not None:
            self.row_count = rows
        if cols is not None:
            self.col_count = cols

    def clear(self):
        self.values = []

    def update(self, values, range_name=None, value_input_option=None):
        self.updated_ranges.append(range_name)
        self.updated_options.append(value_input_option)
        start_row = int(range_name[1:]) - 1
        for offset, row in enumerate(values):
            target_row = start_row + offset
            while len(self.values) <= target_row:
                self.values.append([])
            self.values[target_row] = list(row)


class GoogleSheetsSyncTests(unittest.TestCase):
    def create_workbook(self, path: Path, sheet_name: str, rows):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = sheet_name
        for row in rows:
            sheet.append(row)
        workbook.save(path)
        workbook.close()

    def test_table_extraction_retries_when_page_replaces_table(self):
        expected = (["LH Trip"], [["LT-1"]], "Resumo")
        with (
            patch.object(
                planilha_linehaul,
                "_find_sections_with_text",
                return_value=["section"],
            ),
            patch.object(
                planilha_linehaul,
                "_extract_table_data",
                side_effect=[
                    StaleElementReferenceException(),
                    expected,
                ],
            ) as extract,
        ):
            result = _extract_current_table_data(object())

        self.assertEqual(result, expected)
        self.assertEqual(extract.call_count, 2)

    def test_empty_collection_preserves_last_workbook_and_signals_retry(self):
        with tempfile.TemporaryDirectory() as directory:
            output_path = Path(directory) / "dados_SOC-PR4.xlsx"
            output_path.write_bytes(b"previous valid workbook")
            with patch.object(planilha_linehaul, "_write_spreadsheet") as write:
                with self.assertRaises(NoDataAvailableError):
                    _save_collection_if_available(
                        ["LH Trip"], [], "", output_path
                    )

            write.assert_not_called()
            self.assertEqual(
                output_path.read_bytes(), b"previous valid workbook"
            )

    def test_current_sheet_is_replaced_with_latest_snapshot(self):
        with tempfile.TemporaryDirectory() as directory:
            workbook_path = Path(directory) / "current.xlsx"
            self.create_workbook(
                workbook_path,
                "Viagens",
                [
                    ["Resumo"],
                    [None],
                    [None],
                    ["LH Trip", "Motorista"],
                    ["LT-1", "Ana"],
                    ["LT-2", "Bia"],
                ],
            )
            worksheet = FakeWorksheet([["stale data"]])

            synced_rows = _replace_google_sheet(worksheet, workbook_path)

            self.assertEqual(synced_rows, 2)
            self.assertEqual(
                worksheet.values[3:],
                [
                    ["LH Trip", "Motorista"],
                    ["LT-1", "Ana"],
                    ["LT-2", "Bia"],
                ],
            )
            self.assertEqual(worksheet.values[0], ["Resumo", ""])
            self.assertEqual(worksheet.updated_options, ["RAW"])

    def test_finished_sheet_appends_only_missing_trips(self):
        with tempfile.TemporaryDirectory() as directory:
            history_path = Path(directory) / "history.xlsx"
            self.create_workbook(
                history_path,
                "Finalizados",
                [
                    ["LH Trip", "Motorista"],
                    ["LT-1", "Ana"],
                    ["LT-2", "Bia"],
                ],
            )
            worksheet = FakeWorksheet(
                [["LH Trip", "Motorista"], ["LT-1", "Ana"]]
            )

            first_sync = _sync_finished_google_sheet(
                worksheet, history_path
            )
            second_sync = _sync_finished_google_sheet(
                worksheet, history_path
            )

            self.assertEqual(first_sync, 1)
            self.assertEqual(second_sync, 0)
            self.assertEqual(worksheet.values[-1], ["LT-2", "Bia"])

    def test_empty_finished_sheet_receives_existing_local_history(self):
        with tempfile.TemporaryDirectory() as directory:
            history_path = Path(directory) / "history.xlsx"
            self.create_workbook(
                history_path,
                "Finalizados",
                [
                    ["LH Trip", "Motorista"],
                    ["LT-1", "Ana"],
                ],
            )
            worksheet = FakeWorksheet([[""]])

            synced_rows = _sync_finished_google_sheet(
                worksheet, history_path
            )

            self.assertEqual(synced_rows, 1)
            self.assertEqual(
                worksheet.values,
                [["LH Trip", "Motorista"], ["LT-1", "Ana"]],
            )

    def test_comparison_archives_departures_then_rotates_snapshot(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            snapshot_path = root / "H-API-PR1.xlsx"
            current_path = root / "dados_SOC-PR1.xlsx"
            history_path = root / "motoristas_finalizado.xlsx"
            headers = ["LH Trip", "Motorista"]
            self.create_workbook(
                snapshot_path,
                "Viagens",
                [headers, ["LT-1", "Ana"], ["LT-2", "Bia"]],
            )

            self.create_workbook(
                current_path,
                "Viagens",
                [headers, ["LT-2", "Bia"], ["LT-3", "Caio"]],
            )
            first_added, first_had_snapshot = _compare_site_snapshot(
                snapshot_path, current_path, history_path
            )
            _replace_hapi_snapshot(current_path, snapshot_path)

            self.create_workbook(
                current_path,
                "Viagens",
                [headers, ["LT-3", "Caio"]],
            )
            second_added, second_had_snapshot = _compare_site_snapshot(
                snapshot_path, current_path, history_path
            )
            _replace_hapi_snapshot(current_path, snapshot_path)

            _, _, trip_column, archived_rows = _read_trip_workbook(
                history_path
            )
            _, _, snapshot_trip_column, snapshot_rows = _read_trip_workbook(
                snapshot_path
            )

            self.assertEqual(first_added, 1)
            self.assertEqual(second_added, 1)
            self.assertTrue(first_had_snapshot)
            self.assertTrue(second_had_snapshot)
            self.assertEqual(
                [
                    row[trip_column]
                    for row in archived_rows
                ],
                ["LT-1", "LT-2"],
            )
            self.assertEqual(
                [
                    row[snapshot_trip_column]
                    for row in snapshot_rows
                ],
                ["LT-3"],
            )
            history_headers = _read_trip_workbook(history_path)[1]
            self.assertEqual(
                history_headers[
                    HISTORY_EVENT_COLUMN - 1 : HISTORY_TIME_COLUMN
                ],
                [HISTORY_EVENT_HEADER, HISTORY_TIME_HEADER],
            )
            self.assertTrue(
                all(
                    row[HISTORY_EVENT_COLUMN - 1] == "Descarregado"
                    and re.fullmatch(
                        r"\d{2}/\d{2}/\d{4} \d{2}:\d{2}",
                        str(row[HISTORY_TIME_COLUMN - 1]),
                    )
                    for row in archived_rows
                )
            )

    def test_first_collection_creates_history_without_false_finalizations(
        self,
    ):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            snapshot_path = root / "H-API-PR4.xlsx"
            current_path = root / "dados_SOC-PR4.xlsx"
            history_path = root / "motoristas_finalizados_PR4.xlsx"
            headers = ["LH Trip", "Motorista"]
            self.create_workbook(
                current_path,
                "Viagens",
                [headers, ["LT-1", "Ana"], ["LT-2", "Bia"]],
            )

            finalized_count, had_previous_snapshot = (
                _compare_site_snapshot(
                    snapshot_path, current_path, history_path
                )
            )
            _replace_hapi_snapshot(current_path, snapshot_path)

            _, _, _, history_rows = _read_trip_workbook(history_path)
            _, _, trip_column, snapshot_rows = _read_trip_workbook(
                snapshot_path
            )

            self.assertEqual(finalized_count, 0)
            self.assertFalse(had_previous_snapshot)
            self.assertEqual(history_rows, [])
            self.assertEqual(
                [row[trip_column] for row in snapshot_rows],
                ["LT-1", "LT-2"],
            )

    def test_existing_history_is_migrated_with_event_and_unknown_time_blank(
        self,
    ):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source_path = root / "H-API-PR1.xlsx"
            current_path = root / "dados_SOC-PR1.xlsx"
            history_path = root / "motoristas_finalizado.xlsx"
            headers = ["LH Trip"] + [
                f"Campo {column}" for column in range(2, 17)
            ]
            self.create_workbook(
                source_path,
                "Viagens",
                [headers, ["LT-1"] + ["valor"] * 15],
            )
            self.create_workbook(
                current_path,
                "Viagens",
                [headers],
            )
            self.create_workbook(
                history_path,
                "Finalizados",
                [headers, ["LT-ANTIGA"] + ["historico"] * 15],
            )

            added = _update_finished_drivers(
                source_path, current_path, history_path
            )
            _, history_headers, trip_column, history_rows = (
                _read_trip_workbook(history_path)
            )
            by_trip = {
                row[trip_column]: row
                for row in history_rows
            }

            self.assertEqual(added, 1)
            self.assertEqual(
                history_headers[
                    HISTORY_EVENT_COLUMN - 1 : HISTORY_TIME_COLUMN
                ],
                [HISTORY_EVENT_HEADER, HISTORY_TIME_HEADER],
            )
            self.assertEqual(
                by_trip["LT-ANTIGA"][HISTORY_EVENT_COLUMN - 1],
                "Descarregado",
            )
            self.assertEqual(
                by_trip["LT-ANTIGA"][HISTORY_TIME_COLUMN - 1],
                None,
            )
            self.assertEqual(
                by_trip["LT-1"][HISTORY_EVENT_COLUMN - 1],
                "Descarregado",
            )
            self.assertRegex(
                by_trip["LT-1"][HISTORY_TIME_COLUMN - 1],
                r"^\d{2}/\d{2}/\d{4} \d{2}:\d{2}$",
            )

    def test_google_history_migrates_columns_and_appends_timestamped_rows(
        self,
    ):
        with tempfile.TemporaryDirectory() as directory:
            history_path = Path(directory) / "history.xlsx"
            source_headers = ["LH Trip"] + [
                f"Campo {column}" for column in range(2, 17)
            ]
            history_headers = (
                source_headers
                + [""] * (HISTORY_EVENT_COLUMN - 1 - len(source_headers))
                + [HISTORY_EVENT_HEADER, HISTORY_TIME_HEADER]
            )
            existing_values = ["LT-1"] + ["valor"] * 15
            new_values = ["LT-2"] + ["novo"] * 15
            existing_row = (
                existing_values
                + [""] * (HISTORY_EVENT_COLUMN - 1 - len(existing_values))
                + ["Descarregado", "02:30"]
            )
            new_row = (
                new_values
                + [""] * (HISTORY_EVENT_COLUMN - 1 - len(new_values))
                + ["Descarregado", "02:45"]
            )
            self.create_workbook(
                history_path,
                "Finalizados",
                [history_headers, existing_row, new_row],
            )
            worksheet = FakeWorksheet(
                [source_headers, existing_values]
            )

            added = _sync_finished_google_sheet(
                worksheet, history_path
            )
            remote_rows = {
                row[0]: row
                for row in worksheet.values[1:]
            }

            self.assertEqual(added, 1)
            self.assertEqual(
                worksheet.values[0][
                    HISTORY_EVENT_COLUMN - 1 : HISTORY_TIME_COLUMN
                ],
                [HISTORY_EVENT_HEADER, HISTORY_TIME_HEADER],
            )
            self.assertEqual(
                remote_rows["LT-1"][HISTORY_EVENT_COLUMN - 1],
                "Descarregado",
            )
            self.assertEqual(
                remote_rows["LT-1"][HISTORY_TIME_COLUMN - 1],
                "02:30",
            )
            self.assertEqual(
                remote_rows["LT-2"][HISTORY_TIME_COLUMN - 1],
                "02:45",
            )


if __name__ == "__main__":
    unittest.main()
