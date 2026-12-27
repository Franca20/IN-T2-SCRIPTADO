import os
import shutil
import tempfile
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from urllib.parse import urlsplit

import gspread
from dotenv import load_dotenv
from gspread.worksheet import Worksheet
from openpyxl import Workbook, load_workbook
from selenium import webdriver
from selenium.common.exceptions import (
    InvalidSessionIdException,
    NoSuchFrameException,
    StaleElementReferenceException,
    TimeoutException,
)
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

FILTER_INPUT_ID = "fDestTxt"
FILTER_INPUT_XPATH = "/html/body/div[2]/div/div[3]/div/label[3]/div/input"
SECTION_SELECTOR = ".secao"
LOADING_OVERLAY_ID = "carregando"
WAIT_SECONDS = 30
REFRESH_INTERVAL_SECONDS = 5 * 60
GOOGLE_SHEETS_URL = (
    "https://docs.google.com/spreadsheets/d/"
    "1_z3GBGd1czTMLUdkOxIsYM3XSdgGUX_bgHSAJ411d-o/edit"
)
HISTORY_EVENT_COLUMN = 22
HISTORY_TIME_COLUMN = 23
HISTORY_EVENT_HEADER = "evento"
HISTORY_TIME_HEADER = "horario"
GOOGLE_ADVANCE_XPATH = (
    "/html/body/div[2]/div[1]/div[1]/div[2]/c-wiz/main/div[3]/div/"
    "div/div/div/button/span"
)
GOOGLE_PASSWORD_XPATH = (
    "/html/body/div[2]/div[1]/div[1]/div[2]/c-wiz/main/div[2]/div/"
    "div/div/span/section[2]/div/div/div[1]/div[1]/div/div/div/div/"
    "div[1]/div/div[1]/input"
)


@dataclass(frozen=True)
class SiteConfig:
    filter_value: str
    current_filename: str
    snapshot_filename: str
    history_filename: str
    current_worksheet_title: str
    finished_worksheet_title: str


@dataclass(frozen=True)
class SiteRuntime:
    config: SiteConfig
    current_path: Path
    snapshot_path: Path
    history_path: Path
    current_worksheet: Worksheet
    finished_worksheet: Worksheet


class NoDataAvailableError(Exception):
    pass


SITE_CONFIGS = (
    SiteConfig(
        filter_value="SOC-PR1",
        current_filename="dados_SOC-PR1.xlsx",
        snapshot_filename="H-API-PR1.xlsx",
        history_filename="motoristas_finalizado.xlsx",
        current_worksheet_title="dados_SOC-PR1",
        finished_worksheet_title="motoristas_finalizado",
    ),
    SiteConfig(
        filter_value="SOC-PR4",
        current_filename="dados_SOC-PR4.xlsx",
        snapshot_filename="H-API-PR4.xlsx",
        history_filename="motoristas_finalizados_PR4.xlsx",
        current_worksheet_title="dados_SOC-PR4",
        finished_worksheet_title="motoristas_finalizados_PR4",
    ),
)


def _find_visible_filter_in_context(
    driver: webdriver.Chrome, depth: int = 0
):
    for by, selector in (
        (By.ID, FILTER_INPUT_ID),
        (By.XPATH, FILTER_INPUT_XPATH),
    ):
        for element in driver.find_elements(by, selector):
            if element is None:
                continue
            try:
                if element.is_displayed():
                    return element
            except StaleElementReferenceException:
                continue

    if depth >= 4:
        return False
    for frame in driver.find_elements(By.TAG_NAME, "iframe"):
        try:
            driver.switch_to.frame(frame)
        except (NoSuchFrameException, StaleElementReferenceException):
            continue
        element = _find_visible_filter_in_context(driver, depth + 1)
        if element:
            return element
        driver.switch_to.parent_frame()
    return False


def _find_visible_filter(driver: webdriver.Chrome):
    driver.switch_to.default_content()
    return _find_visible_filter_in_context(driver)


def _find_sections_with_text_in_context(
    driver: webdriver.Chrome, depth: int = 0
):
    sections = [
        section
        for section in driver.find_elements(By.CSS_SELECTOR, SECTION_SELECTOR)
        if section.text.strip()
    ]
    if sections:
        return sections

    if depth >= 4:
        return False
    for frame in driver.find_elements(By.TAG_NAME, "iframe"):
        try:
            driver.switch_to.frame(frame)
        except (NoSuchFrameException, StaleElementReferenceException):
            continue
        matching_sections = _find_sections_with_text_in_context(
            driver, depth + 1
        )
        if matching_sections:
            return matching_sections
        driver.switch_to.parent_frame()
    return False


def _find_sections_with_text(driver: webdriver.Chrome):
    driver.switch_to.default_content()
    return _find_sections_with_text_in_context(driver)


def _loading_overlay_is_hidden(driver: webdriver.Chrome) -> bool:
    for overlay in driver.find_elements(By.ID, LOADING_OVERLAY_ID):
        if overlay is None:
            continue
        try:
            if overlay.is_displayed():
                return False
        except StaleElementReferenceException:
            continue
    return True


def _select_saved_google_account(driver: webdriver.Chrome, email: str) -> bool:
    target_email = email.strip().casefold()
    if not target_email:
        return False

    hostname = urlsplit(driver.current_url).hostname
    if hostname is None or hostname.casefold() != "accounts.google.com":
        return False

    def matching_account(browser: webdriver.Chrome):
        for element in browser.find_elements(
            By.CSS_SELECTOR, "[data-identifier], [data-email]"
        ):
            identifiers = (
                element.get_attribute("data-identifier"),
                element.get_attribute("data-email"),
            )
            if (
                element.is_displayed()
                and element.is_enabled()
                and any(
                    identifier
                    and identifier.strip().casefold() == target_email
                    for identifier in identifiers
                )
            ):
                return element
        return False

    try:
        account = WebDriverWait(driver, 5).until(matching_account)
    except TimeoutException:
        try:
            email_field = WebDriverWait(driver, 5).until(
                EC.visibility_of_element_located((By.ID, "identifierId"))
            )
        except TimeoutException:
            return False

        email_field.send_keys(email)
        print("E-mail preenchido no formulario Google.")
        return True

    account.click()
    print("Conta Google salva selecionada.")
    return True


def _submit_saved_google_password(
    driver: webdriver.Chrome, account_selected: bool, password: str
) -> bool:
    if not account_selected or not password:
        return False

    hostname = urlsplit(driver.current_url).hostname
    if hostname is None or hostname.casefold() != "accounts.google.com":
        return False

    try:
        advance_button = WebDriverWait(driver, WAIT_SECONDS).until(
            EC.element_to_be_clickable((By.XPATH, GOOGLE_ADVANCE_XPATH))
        )
    except TimeoutException:
        return False

    advance_button.click()
    try:
        password_field = WebDriverWait(driver, 60).until(
            EC.visibility_of_element_located((By.XPATH, GOOGLE_PASSWORD_XPATH))
        )
    except TimeoutException:
        return False

    hostname = urlsplit(driver.current_url).hostname
    if hostname is None or hostname.casefold() != "accounts.google.com":
        return False

    password_field.send_keys(password)
    password_field.send_keys(Keys.ENTER)
    print("Senha enviada ao formulario Google da conta selecionada.")
    return True


def _extract_table_data(sections):
    for section in sections:
        tables = section.find_elements(By.CSS_SELECTOR, "table")
        if not tables:
            continue

        rows = tables[0].find_elements(By.CSS_SELECTOR, "tr")
        header_index = next(
            (
                index
                for index, row in enumerate(rows)
                if row.find_elements(By.CSS_SELECTOR, "th")
            ),
            None,
        )
        if header_index is None:
            continue

        headers = [
            (cell.text or "").strip().replace("▾", "").strip()
            for cell in rows[header_index].find_elements(
                By.CSS_SELECTOR, "th, td"
            )
        ]
        if not headers or not any(headers):
            continue

        data_rows = []
        for row in rows[header_index + 1 :]:
            values = [
                (cell.text or "").strip()
                for cell in row.find_elements(By.CSS_SELECTOR, "th, td")
            ]
            if any(values):
                values.extend([""] * (len(headers) - len(values)))
                data_rows.append(values[: len(headers)])

        summary_elements = section.find_elements(By.CSS_SELECTOR, ".sec-cab")
        summary = (
            (summary_elements[0].text or "").strip()
            if summary_elements
            else ""
        )
        return headers, data_rows, summary

    raise TimeoutException("Nao encontrei a tabela de viagens dentro de .secao.")


def _extract_current_table_data(driver: webdriver.Chrome):
    def extract_if_stable(browser: webdriver.Chrome):
        sections = _find_sections_with_text(browser)
        if not sections:
            return False
        try:
            return _extract_table_data(sections)
        except StaleElementReferenceException:
            return False

    return WebDriverWait(
        driver, WAIT_SECONDS, poll_frequency=0.1
    ).until(extract_if_stable)


def _write_spreadsheet(
    headers: list[str],
    rows: list[list[str]],
    summary: str,
    output_path: Path,
) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Viagens"
    sheet["A2"] = summary

    header_row = 4
    for column, header in enumerate(headers, start=1):
        sheet.cell(row=header_row, column=column, value=header)

    for row_number, values in enumerate(rows, start=header_row + 1):
        for column, value in enumerate(values, start=1):
            sheet.cell(row=row_number, column=column, value=value)

    workbook.save(output_path)


def _save_collection_if_available(
    headers: list[str],
    rows: list[list[str]],
    summary: str,
    output_path: Path,
) -> int:
    if not rows:
        raise NoDataAvailableError(
            "A consulta ainda nao retornou viagens."
        )
    _write_spreadsheet(headers, rows, summary, output_path)
    return len(rows)


def _normalize_trip_id(value) -> str:
    return str(value).strip().casefold() if value is not None else ""


def _read_trip_table(sheet):
    rows = sheet.iter_rows(values_only=True)
    for row_number, row in enumerate(rows, start=1):
        header_values = list(row)
        trip_column = next(
            (
                index
                for index, value in enumerate(header_values)
                if _normalize_trip_id(value) == "lh trip"
            ),
            None,
        )
        if trip_column is None:
            continue

        while header_values and not str(header_values[-1] or "").strip():
            header_values.pop()
        headers = [
            str(value).strip() if value is not None else ""
            for value in header_values
        ]
        data_rows = []
        for data_row in rows:
            values = list(data_row[: len(headers)])
            if any(value is not None and str(value).strip() for value in values):
                values.extend([None] * (len(headers) - len(values)))
                data_rows.append(values[: len(headers)])
        return row_number, headers, trip_column, data_rows
    return None


def _read_trip_workbook(path: Path):
    if not path.is_file() or path.stat().st_size == 0:
        raise FileNotFoundError(f"Arquivo de comparacao ausente ou vazio: {path}")

    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        for sheet in workbook.worksheets:
            result = _read_trip_table(sheet)
            if result is not None:
                return result
    finally:
        workbook.close()

    raise RuntimeError(f"Nao encontrei o cabecalho 'LH Trip' em {path}.")


def _finished_history_headers(source_headers: list[str]) -> list[str]:
    if len(source_headers) >= HISTORY_EVENT_COLUMN:
        raise RuntimeError(
            "Nao ha espaco para as colunas evento e horario em V e W."
        )

    headers = list(source_headers)
    headers.extend([""] * (HISTORY_EVENT_COLUMN - 1 - len(headers)))
    headers.extend([HISTORY_EVENT_HEADER, HISTORY_TIME_HEADER])
    return headers


def _migrate_finished_history(
    history_path: Path, source_headers: list[str]
) -> bool:
    _finished_history_headers(source_headers)
    workbook = load_workbook(history_path)
    modified = False
    try:
        history_sheet = None
        history_header_row = None
        history_headers = None
        history_trip_column = None
        for sheet in workbook.worksheets:
            result = _read_trip_table(sheet)
            if result is not None:
                (
                    history_header_row,
                    history_headers,
                    history_trip_column,
                    _,
                ) = result
                history_sheet = sheet
                break

        if (
            history_sheet is None
            or history_header_row is None
            or history_headers is None
            or history_trip_column is None
        ):
            raise RuntimeError(
                f"Nao encontrei o cabecalho 'LH Trip' em {history_path}."
            )
        if [
            _normalize_trip_id(header)
            for header in history_headers[: len(source_headers)]
        ] != [_normalize_trip_id(header) for header in source_headers]:
            raise RuntimeError(
                "Os cabecalhos do historico nao correspondem aos da "
                "referencia de viagens."
            )

        for column, expected_header in (
            (HISTORY_EVENT_COLUMN, HISTORY_EVENT_HEADER),
            (HISTORY_TIME_COLUMN, HISTORY_TIME_HEADER),
        ):
            existing_header = (
                history_headers[column - 1]
                if column <= len(history_headers)
                else ""
            )
            if (
                existing_header
                and _normalize_trip_id(existing_header)
                != _normalize_trip_id(expected_header)
            ):
                raise RuntimeError(
                    f"A coluna {column} do historico ja "
                    "possui outro cabecalho."
                )
            header_cell = history_sheet.cell(
                row=history_header_row, column=column
            )
            if header_cell.value != expected_header:
                header_cell.value = expected_header
                modified = True

        for row_number in range(
            history_header_row + 1, history_sheet.max_row + 1
        ):
            trip_id = _normalize_trip_id(
                history_sheet.cell(
                    row=row_number, column=history_trip_column + 1
                ).value
            )
            if not trip_id:
                continue
            event_cell = history_sheet.cell(
                row=row_number, column=HISTORY_EVENT_COLUMN
            )
            if event_cell.value != "Descarregado":
                event_cell.value = "Descarregado"
                modified = True

        if modified:
            workbook.save(history_path)
        return modified
    finally:
        workbook.close()


def _update_finished_drivers(
    source_path: Path, current_path: Path, history_path: Path
) -> int:
    _, source_headers, source_trip_column, source_rows = _read_trip_workbook(
        source_path
    )
    _, _, current_trip_column, current_rows = _read_trip_workbook(current_path)

    current_trip_ids = {
        _normalize_trip_id(row[current_trip_column])
        for row in current_rows
        if current_trip_column < len(row)
        and _normalize_trip_id(row[current_trip_column])
    }

    history_is_new = (
        not history_path.is_file() or history_path.stat().st_size == 0
    )
    history_modified = history_is_new
    if history_is_new:
        finished_headers = _finished_history_headers(source_headers)
        history_workbook = Workbook()
        history_sheet = history_workbook.active
        history_sheet.title = "Finalizados"
        history_sheet.append(finished_headers)
        history_trip_column = source_trip_column
        history_trip_ids: set[str] = set()
    else:
        _migrate_finished_history(history_path, source_headers)
        history_workbook = load_workbook(history_path)
        history_sheet = None
        history_headers = None
        history_trip_column = None
        history_rows = []
        for sheet in history_workbook.worksheets:
            result = _read_trip_table(sheet)
            if result is not None:
                (
                    _,
                    history_headers,
                    history_trip_column,
                    history_rows,
                ) = result
                history_sheet = sheet
                break
        if (
            history_sheet is None
            or history_headers is None
        ):
            history_workbook.close()
            raise RuntimeError(
                f"Nao encontrei o cabecalho 'LH Trip' em {history_path}."
            )
        if [
            _normalize_trip_id(header)
            for header in history_headers[: len(source_headers)]
        ] != [_normalize_trip_id(header) for header in source_headers]:
            history_workbook.close()
            raise RuntimeError(
                "Os cabecalhos do historico nao correspondem aos da "
                "referencia de viagens."
            )

        history_trip_ids = {
            _normalize_trip_id(row[history_trip_column])
            for row in history_rows
            if history_trip_column < len(row)
            and _normalize_trip_id(row[history_trip_column])
        }

    added_count = 0
    for row in source_rows:
        trip_id = (
            _normalize_trip_id(row[source_trip_column])
            if source_trip_column < len(row)
            else ""
        )
        if (
            trip_id
            and trip_id not in current_trip_ids
            and trip_id not in history_trip_ids
        ):
            history_values = [None] * HISTORY_TIME_COLUMN
            for column, value in enumerate(
                row[: len(source_headers)], start=1
            ):
                history_values[column - 1] = value
            history_values[HISTORY_EVENT_COLUMN - 1] = "Descarregado"
            history_values[HISTORY_TIME_COLUMN - 1] = (
                datetime.now().astimezone().strftime("%d/%m/%Y %H:%M")
            )
            history_sheet.append(history_values)
            history_trip_ids.add(trip_id)
            added_count += 1

    if history_modified or added_count:
        history_workbook.save(history_path)
    history_workbook.close()
    return added_count


def _compare_site_snapshot(
    snapshot_path: Path, current_path: Path, history_path: Path
) -> tuple[int, bool]:
    snapshot_exists = (
        snapshot_path.is_file() and snapshot_path.stat().st_size > 0
    )
    comparison_path = snapshot_path if snapshot_exists else current_path
    finalized_count = _update_finished_drivers(
        comparison_path, current_path, history_path
    )
    return finalized_count, snapshot_exists


def _replace_hapi_snapshot(current_path: Path, snapshot_path: Path) -> None:
    if not current_path.is_file() or current_path.stat().st_size == 0:
        raise FileNotFoundError(
            f"Coleta atual ausente ou vazia: {current_path}"
        )

    with tempfile.NamedTemporaryFile(
        prefix=f".{snapshot_path.stem}-",
        suffix=snapshot_path.suffix,
        dir=snapshot_path.parent,
        delete=False,
    ) as temporary_file:
        temporary_path = Path(temporary_file.name)

    try:
        shutil.copyfile(current_path, temporary_path)
        os.replace(temporary_path, snapshot_path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()


def _google_sheet_value(value):
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.isoformat()
    if isinstance(value, (str, int, float, bool)):
        return value
    return str(value)


def _read_google_sheet_values(path: Path, sheet_name: str):
    if not path.is_file() or path.stat().st_size == 0:
        raise FileNotFoundError(f"Arquivo para envio ausente ou vazio: {path}")

    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet_name not in workbook.sheetnames:
            raise RuntimeError(
                f"A aba '{sheet_name}' nao foi encontrada em {path}."
            )
        sheet = workbook[sheet_name]
        values = [
            [_google_sheet_value(value) for value in row]
            for row in sheet.iter_rows(values_only=True)
        ]
    finally:
        workbook.close()

    while values and not any(value != "" for value in values[-1]):
        values.pop()
    column_count = max((len(row) for row in values), default=0)
    while column_count and all(
        len(row) < column_count or row[column_count - 1] == ""
        for row in values
    ):
        column_count -= 1
    return [
        row[:column_count] + [""] * (column_count - len(row))
        for row in values
    ]


def _ensure_worksheet_capacity(worksheet, row_count: int, column_count: int):
    rows = max(worksheet.row_count, row_count)
    columns = max(worksheet.col_count, column_count)
    if rows != worksheet.row_count or columns != worksheet.col_count:
        worksheet.resize(rows=rows, cols=columns)


def _get_or_create_worksheet(spreadsheet, title: str):
    try:
        return spreadsheet.worksheet(title)
    except gspread.exceptions.WorksheetNotFound:
        return spreadsheet.add_worksheet(title=title, rows=1000, cols=26)


def _replace_google_sheet(worksheet, workbook_path: Path) -> int:
    values = _read_google_sheet_values(workbook_path, "Viagens")
    if not values:
        raise RuntimeError(
            f"Nao ha dados para enviar de {workbook_path}."
        )

    _ensure_worksheet_capacity(worksheet, len(values), len(values[0]))
    worksheet.clear()
    worksheet.update(
        values, range_name="A1", value_input_option="RAW"
    )
    return max(0, len(values) - 4)


def _find_trip_header(values):
    for row_index, row in enumerate(values):
        headers = list(row)
        while headers and not str(headers[-1] or "").strip():
            headers.pop()
        trip_column = next(
            (
                index
                for index, value in enumerate(headers)
                if _normalize_trip_id(value) == "lh trip"
            ),
            None,
        )
        if trip_column is not None:
            return row_index, headers, trip_column
    return None


def _sync_finished_google_sheet(
    worksheet, history_path: Path
) -> int:
    _, headers, trip_column, history_rows = _read_trip_workbook(history_path)
    local_values = [
        headers,
        *[
            [
                _google_sheet_value(value)
                for value in row[: len(headers)]
            ]
            for row in history_rows
        ],
    ]
    local_values = [
        row + [""] * (len(headers) - len(row))
        for row in local_values
    ]

    remote_values = worksheet.get_all_values()
    if not any(
        value is not None and str(value).strip()
        for row in remote_values
        for value in row
    ):
        remote_values = []

    if not remote_values:
        _ensure_worksheet_capacity(
            worksheet, len(local_values), len(headers)
        )
        worksheet.update(
            local_values, range_name="A1", value_input_option="RAW"
        )
        return len(history_rows)

    remote_header = _find_trip_header(remote_values)
    if remote_header is None:
        raise RuntimeError(
            "A aba de finalizados no Google Sheets nao tem o cabecalho "
            "'LH Trip'; os dados nao foram alterados."
        )

    header_row, remote_headers, remote_trip_column = remote_header
    normalized_remote_headers = [
        _normalize_trip_id(header) for header in remote_headers
    ]
    normalized_local_headers = [
        _normalize_trip_id(header) for header in headers
    ]
    if normalized_remote_headers != normalized_local_headers:
        event_index = HISTORY_EVENT_COLUMN - 1
        time_index = HISTORY_TIME_COLUMN - 1
        has_history_metadata = (
            len(headers) > time_index
            and _normalize_trip_id(headers[event_index])
            == _normalize_trip_id(HISTORY_EVENT_HEADER)
            and _normalize_trip_id(headers[time_index])
            == _normalize_trip_id(HISTORY_TIME_HEADER)
        )
        legacy_headers = list(headers[:event_index])
        while legacy_headers and not str(legacy_headers[-1] or "").strip():
            legacy_headers.pop()
        if not has_history_metadata or normalized_remote_headers != [
            _normalize_trip_id(header) for header in legacy_headers
        ]:
            raise RuntimeError(
                "Os cabecalhos da aba de finalizados no Google Sheets nao "
                "correspondem aos do arquivo de historico."
            )

        local_rows_by_trip = {
            _normalize_trip_id(row[trip_column]): row
            for row in history_rows
            if trip_column < len(row)
            and _normalize_trip_id(row[trip_column])
        }
        migrated_rows = []
        migration_column_count = max(
            len(headers),
            max(
                (len(row) for row in remote_values[header_row:]),
                default=0,
            ),
        )
        for offset, row in enumerate(remote_values[header_row:]):
            migrated_row = [
                _google_sheet_value(value)
                for value in row[:migration_column_count]
            ]
            migrated_row.extend(
                [""] * (migration_column_count - len(migrated_row))
            )
            if offset == 0:
                migrated_row[: len(headers)] = headers
            else:
                remote_trip_id = (
                    _normalize_trip_id(row[remote_trip_column])
                    if remote_trip_column < len(row)
                    else ""
                )
                if remote_trip_id:
                    local_row = local_rows_by_trip.get(remote_trip_id, [])
                    local_event = (
                        local_row[event_index]
                        if event_index < len(local_row)
                        else ""
                    )
                    local_time = (
                        local_row[time_index]
                        if time_index < len(local_row)
                        else ""
                    )
                    migrated_row[event_index] = (
                        _google_sheet_value(local_event)
                        or "Descarregado"
                    )
                    if local_time:
                        migrated_row[time_index] = _google_sheet_value(
                            local_time
                        )

            migrated_rows.append(migrated_row)

        _ensure_worksheet_capacity(
            worksheet,
            header_row + len(migrated_rows),
            migration_column_count,
        )
        worksheet.update(
            migrated_rows,
            range_name=f"A{header_row + 1}",
            value_input_option="RAW",
        )
        remote_values = worksheet.get_all_values()
        migrated_header = _find_trip_header(remote_values)
        if migrated_header is None:
            raise RuntimeError(
                "A migracao do cabecalho de finalizados no Google Sheets "
                "nao foi concluida."
            )
        header_row, remote_headers, remote_trip_column = migrated_header
        if [
            _normalize_trip_id(header) for header in remote_headers
        ] != normalized_local_headers:
            raise RuntimeError(
                "Os cabecalhos da aba de finalizados no Google Sheets "
                "continuam diferentes apos a migracao."
            )

    remote_trip_ids = {
        _normalize_trip_id(row[remote_trip_column])
        for row in remote_values[header_row + 1 :]
        if remote_trip_column < len(row)
        and _normalize_trip_id(row[remote_trip_column])
    }
    new_rows = []
    for row in history_rows:
        trip_id = (
            _normalize_trip_id(row[trip_column])
            if trip_column < len(row)
            else ""
        )
        if trip_id and trip_id not in remote_trip_ids:
            remote_trip_ids.add(trip_id)
            new_rows.append(
                [
                    _google_sheet_value(value)
                    for value in row[: len(headers)]
                ]
                + [""] * max(0, len(headers) - len(row))
            )

    if new_rows:
        start_row = max(len(remote_values) + 1, header_row + 2)
        _ensure_worksheet_capacity(
            worksheet, start_row + len(new_rows) - 1, len(headers)
        )
        worksheet.update(
            new_rows,
            range_name=f"A{start_row}",
            value_input_option="RAW",
        )
    return len(new_rows)


def _wait_for_filter(driver: webdriver.Chrome):
    try:
        return WebDriverWait(driver, WAIT_SECONDS).until(_find_visible_filter)
    except TimeoutException:
        print(
            "Se o Google pedir, conclua o login manualmente nesta janela. "
            "Aguardando a planilha carregar.",
            flush=True,
        )
        return WebDriverWait(driver, 600).until(_find_visible_filter)


def _update_workbook(
    driver: webdriver.Chrome, output_path: Path, filter_value: str
) -> int:
    filter_input = _wait_for_filter(driver)
    WebDriverWait(driver, 120).until(_loading_overlay_is_hidden)
    filter_input = _find_visible_filter_in_context(driver)
    if not filter_input:
        raise TimeoutException("O campo de filtro desapareceu durante o carregamento.")

    driver.execute_script(
        "arguments[0].scrollIntoView({block: 'center'});", filter_input
    )
    filter_input.click()
    filter_input.send_keys(Keys.CONTROL, "a")
    filter_input.send_keys(filter_value)
    filter_input.send_keys(Keys.ENTER)
    WebDriverWait(driver, 120).until(_loading_overlay_is_hidden)

    try:
        headers, rows, summary = _extract_current_table_data(driver)
    except TimeoutException as error:
        raise NoDataAvailableError(
            "A pagina ainda nao exibiu dados para esta consulta."
        ) from error

    return _save_collection_if_available(
        headers, rows, summary, output_path
    )


def main() -> None:
    project_root = Path(__file__).resolve().parents[2]
    load_dotenv(dotenv_path=project_root / ".env")

    spreadsheet_url = os.getenv("planilha_linehaul")
    if not spreadsheet_url:
        raise RuntimeError(
            "A variavel 'planilha_linehaul' nao foi encontrada no arquivo .env."
        )

    local_app_data = Path(
        os.getenv("LOCALAPPDATA", Path.home() / "AppData" / "Local")
    )
    default_credentials_path = str(
        local_app_data
        / "PlanilhaLinehaul"
        / "google-sheets-service-account.json"
    )
    credentials_path = Path(
        os.getenv(
            "google_sheets_credentials", default_credentials_path
        )
    ).expanduser()
    if not credentials_path.is_file():
        raise FileNotFoundError(
            "Credencial do Google Sheets nao encontrada em "
            f"{credentials_path}. Consulte a configuracao no README."
        )

    destination_url = os.getenv(
        "google_sheets_destino", GOOGLE_SHEETS_URL
    ).strip()
    if not destination_url:
        raise RuntimeError(
            "A variavel 'google_sheets_destino' esta vazia."
        )
    sheets_client = gspread.service_account(
        filename=str(credentials_path)
    )
    destination_spreadsheet = sheets_client.open_by_url(destination_url)
    sites = []
    for config in SITE_CONFIGS:
        sites.append(
            SiteRuntime(
                config=config,
                current_path=project_root / config.current_filename,
                snapshot_path=project_root / config.snapshot_filename,
                history_path=project_root / config.history_filename,
                current_worksheet=_get_or_create_worksheet(
                    destination_spreadsheet,
                    config.current_worksheet_title,
                ),
                finished_worksheet=_get_or_create_worksheet(
                    destination_spreadsheet,
                    config.finished_worksheet_title,
                ),
            )
        )

    profile_dir = (
        local_app_data
        / "PlanilhaLinehaul"
        / "ChromeProfile-Automation-PR1-PR4"
    )
    profile_dir.mkdir(parents=True, exist_ok=True)

    options = webdriver.ChromeOptions()
    options.add_argument(f"--user-data-dir={profile_dir}")
    options.add_argument("--profile-directory=Default")
    options.add_argument("--start-maximized")

    driver = webdriver.Chrome(options=options)
    try:
        driver.get(spreadsheet_url)
        google_account = os.getenv("email", "")
        account_selected = False
        if google_account:
            account_selected = _select_saved_google_account(
                driver, google_account
            )
            _submit_saved_google_password(
                driver, account_selected, os.getenv("senha", "")
            )

        first_cycle = True
        while True:
            for site_index, site in enumerate(sites):
                config = site.config
                snapshot_updated = False
                try:
                    if not first_cycle or site_index > 0:
                        driver.refresh()
                    card_count = _update_workbook(
                        driver, site.current_path, config.filter_value
                    )
                    finalized_count, snapshot_exists = _compare_site_snapshot(
                        site.snapshot_path,
                        site.current_path,
                        site.history_path,
                    )
                    try:
                        _replace_hapi_snapshot(
                            site.current_path, site.snapshot_path
                        )
                    except PermissionError as error:
                        print(
                            f"Nao foi possivel atualizar "
                            f"{site.snapshot_path.name}; feche o arquivo se "
                            f"estiver aberto: {error}",
                            flush=True,
                        )
                    else:
                        snapshot_updated = True
                    current_sheet_count = _replace_google_sheet(
                        site.current_worksheet, site.current_path
                    )
                    remote_history_count = _sync_finished_google_sheet(
                        site.finished_worksheet, site.history_path
                    )
                except NoDataAvailableError as error:
                    print(
                        f"{config.filter_value}: {error} Os arquivos e abas "
                        "anteriores foram preservados; nova tentativa no "
                        "proximo ciclo.",
                        flush=True,
                    )
                    continue
                except (
                    TimeoutException,
                    PermissionError,
                    RuntimeError,
                    StaleElementReferenceException,
                    gspread.exceptions.GSpreadException,
                ) as error:
                    print(
                        f"Falha na atualizacao {config.filter_value} "
                        f"({type(error).__name__}): {error}",
                        flush=True,
                    )
                else:
                    timestamp = datetime.now().astimezone().isoformat(
                        timespec="seconds"
                    )
                    print(
                        f"[{timestamp}] {config.filter_value}: "
                        f"{card_count} viagens em {site.current_path}; "
                        f"{finalized_count} novas LTs finalizadas.",
                        flush=True,
                    )
                    if snapshot_updated:
                        if snapshot_exists:
                            print(
                                f"{site.snapshot_path.name} atualizado para "
                                "a proxima comparacao.",
                                flush=True,
                            )
                        else:
                            print(
                                f"{site.snapshot_path.name} inicializado "
                                "com esta coleta como referencia.",
                                flush=True,
                            )
                    print(
                        "Google Sheets atualizado: "
                        f"{current_sheet_count} viagens na aba "
                        f"{config.current_worksheet_title}; "
                        f"{remote_history_count} novas LTs na aba "
                        f"{config.finished_worksheet_title}.",
                        flush=True,
                    )

            first_cycle = False
            print(
                "Proxima coleta de PR1 e PR4 em 5 minutos.",
                flush=True,
            )
            time.sleep(REFRESH_INTERVAL_SECONDS)
    finally:
        try:
            driver.quit()
        except InvalidSessionIdException:
            pass
