import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from planilha_linehaul import (
    _replace_google_sheet,
    _replace_hapi_snapshot,
    _read_trip_workbook,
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
            first_added = _update_finished_drivers(
                snapshot_path, current_path, history_path
            )
            _replace_hapi_snapshot(current_path, snapshot_path)

            self.create_workbook(
                current_path,
                "Viagens",
                [headers, ["LT-3", "Caio"]],
            )
            second_added = _update_finished_drivers(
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


if __name__ == "__main__":
    unittest.main()
