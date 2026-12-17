import os
import shutil
import tempfile
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import urlsplit

import gspread
from dotenv import load_dotenv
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
FILTER_VALUE = "SOC-PR1"
SECTION_SELECTOR = ".secao"
LOADING_OVERLAY_ID = "carregando"
WAIT_SECONDS = 30
REFRESH_INTERVAL_SECONDS = 5 * 60
GOOGLE_SHEETS_URL = (
    "https://docs.google.com/spreadsheets/d/"
    "1_z3GBGd1czTMLUdkOxIsYM3XSdgGUX_bgHSAJ411d-o/edit"
)
CURRENT_DATA_WORKSHEET = "dados_SOC-PR1"
FINISHED_DRIVERS_WORKSHEET = "motoristas_finalizado"
GOOGLE_ADVANCE_XPATH = (
    "/html/body/div[2]/div[1]/div[1]/div[2]/c-wiz/main/div[3]/div/"
    "div/div/div/button/span"
)
GOOGLE_PASSWORD_XPATH = (
    "/html/body/div[2]/div[1]/div[1]/div[2]/c-wiz/main/div[2]/div/"
    "div/div/span/section[2]/div/div/div[1]/div[1]/div/div/div/div/"
    "div[1]/div/div[1]/input"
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
    if history_is_new:
        history_workbook = Workbook()
        history_sheet = history_workbook.active
        history_sheet.title = "Finalizados"
        history_sheet.append(source_headers)
        history_trip_column = source_trip_column
        history_trip_ids: set[str] = set()
    else:
        history_workbook = load_workbook(history_path)
        history_sheet = None
        history_headers = None
        history_trip_column = None
        history_rows = []
        for sheet in history_workbook.worksheets:
            result = _read_trip_table(sheet)
            if result is not None:
                _, history_headers, history_trip_column, history_rows = result
                history_sheet = sheet
                break
        if history_sheet is None or history_headers is None:
            history_workbook.close()
            raise RuntimeError(
                f"Nao encontrei o cabecalho 'LH Trip' em {history_path}."
            )
        if [
            _normalize_trip_id(header) for header in history_headers
        ] != [_normalize_trip_id(header) for header in source_headers]:
            history_workbook.close()
            raise RuntimeError(
                "Os cabecalhos de motoristas_finalizado.xlsx nao correspondem "
                "aos de H-API-PR1.xlsx."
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
            history_sheet.append(row)
            history_trip_ids.add(trip_id)
            added_count += 1

    if history_is_new or added_count:
        history_workbook.save(history_path)
    history_workbook.close()
    return added_count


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
    if [
        _normalize_trip_id(header) for header in remote_headers
    ] != [_normalize_trip_id(header) for header in headers]:
        raise RuntimeError(
            "Os cabecalhos da aba de finalizados no Google Sheets nao "
            "correspondem aos de motoristas_finalizado.xlsx."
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


def _update_workbook(driver: webdriver.Chrome, output_path: Path) -> int:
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
    filter_input.send_keys(FILTER_VALUE)
    filter_input.send_keys(Keys.ENTER)
    WebDriverWait(driver, 120).until(_loading_overlay_is_hidden)

    sections = WebDriverWait(driver, WAIT_SECONDS).until(
        _find_sections_with_text
    )
    headers, rows, summary = _extract_table_data(sections)
    if not rows:
        raise TimeoutException("A tabela de viagens nao retornou linhas de dados.")

    _write_spreadsheet(headers, rows, summary, output_path)
    return len(rows)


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
    current_google_sheet = _get_or_create_worksheet(
        destination_spreadsheet, CURRENT_DATA_WORKSHEET
    )
    finished_google_sheet = _get_or_create_worksheet(
        destination_spreadsheet, FINISHED_DRIVERS_WORKSHEET
    )

    profile_dir = (
        local_app_data / "PlanilhaLinehaul" / "ChromeProfile-Automation"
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

        output_path = project_root / f"dados_{FILTER_VALUE}.xlsx"
        source_path = project_root / "H-API-PR1.xlsx"
        history_path = project_root / "motoristas_finalizado.xlsx"
        first_cycle = True
        while True:
            snapshot_updated = False
            try:
                if not first_cycle:
                    driver.refresh()
                card_count = _update_workbook(driver, output_path)
                finalized_count = _update_finished_drivers(
                    source_path, output_path, history_path
                )
                try:
                    _replace_hapi_snapshot(output_path, source_path)
                except PermissionError as error:
                    print(
                        "Nao foi possivel atualizar H-API-PR1.xlsx; "
                        f"feche o arquivo se estiver aberto: {error}",
                        flush=True,
                    )
                else:
                    snapshot_updated = True
                current_sheet_count = _replace_google_sheet(
                    current_google_sheet, output_path
                )
                remote_history_count = _sync_finished_google_sheet(
                    finished_google_sheet, history_path
                )
            except (
                TimeoutException,
                PermissionError,
                gspread.exceptions.GSpreadException,
            ) as error:
                print(
                    f"Falha nesta atualizacao ({type(error).__name__}): "
                    f"{error}",
                    flush=True,
                )
            else:
                timestamp = datetime.now().astimezone().isoformat(
                    timespec="seconds"
                )
                print(
                    f"[{timestamp}] Planilha atualizada com {card_count} "
                    f"viagens: {output_path}; "
                    f"{finalized_count} novas LTs finalizadas.",
                    flush=True,
                )
                if snapshot_updated:
                    print(
                        "H-API-PR1.xlsx atualizado para a proxima comparacao.",
                        flush=True,
                    )
                print(
                    "Google Sheets atualizado: "
                    f"{current_sheet_count} viagens na aba "
                    f"{CURRENT_DATA_WORKSHEET}; "
                    f"{remote_history_count} novas LTs na aba "
                    f"{FINISHED_DRIVERS_WORKSHEET}.",
                    flush=True,
                )

            first_cycle = False
            print("Proxima coleta em 5 minutos.", flush=True)
            time.sleep(REFRESH_INTERVAL_SECONDS)
    finally:
        try:
            driver.quit()
        except InvalidSessionIdException:
            pass
