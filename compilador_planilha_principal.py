import os
import io
import csv
import sys
import re
import logging
from datetime import datetime
from typing import List, Dict, Any
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload

from common import load_service_account_credentials, execute_with_retries
# =========================
# CONFIGURAÇÕES
# =========================
# IDs/nomes podem ser sobrescritos por variáveis de ambiente; os valores
# abaixo são os defaults de produção.
FOLDER_ID = os.getenv("FOLDER_ID", "1f5Z0f73IZD4rBEssNb9OVtADLVZzttaF")
DEST_FOLDER_ID = os.getenv("DEST_FOLDER_ID", "1QvBJJDh5UzcewdU8EYl2OscVEYkhWtO-")
DEST_CSV_NAME = os.getenv("DEST_CSV_NAME", "COMPILADO.csv")
CSV_START_ROW = 3
CSV_START_COL = 1  # A
_DEFAULT_SOURCE_SPREADSHEET_IDS = [
    "1OTHF2ytEOjGgfE49paARXkz9GjaklOQC_UhiXwUjC2E",
    "1rj2V7CxbZwkan63eCeLkH9G00Gi041IZNC6vwEgq6yI",
    "1oS619l3x_D1mXkvDpw8vs91G6ipZmsK83JqEIwPj7Uk",
    "1FO5tyhXygbbzSmmTGdnm45j4DD_rRFQgEheN8T8Wy70",
    "1dNwj8qWTl1k92PxI9iXwaNZYITnxuKP-kOF1QnZK3Iw",
    "1NV0oObhLHAqnSpJKmeBBHQQxcxwlRh14TKQwO561GEw",
    "1rzT8o6XZi4v8j7CYLky3BD3sT5IPjv1PRb45ipBfbw4",
    "1sGHf-zWXoxjnO20QBw2KWX39BSCzT8rzHdEz1hL7jyU",
    "1gN2tR_LCuRnVCQ9tm2UURnVuMlJPVNEjvmo02TwFQCI",
    "1XmpY8mqkRou-CRY68j1ljHH8W8zcROy7wnwMMSfbV7o",
    "1bqGmVwMVvWP7KtyE3gDsLyOtV8Zwvo76AY49HJI7QLk",
]
# SOURCE_SPREADSHEET_IDS aceita uma lista separada por vírgulas via env var.
SOURCE_SPREADSHEET_IDS = [
    s.strip()
    for s in os.getenv("SOURCE_SPREADSHEET_IDS", ",".join(_DEFAULT_SOURCE_SPREADSHEET_IDS)).split(",")
    if s.strip()
]
SOURCE_SHEET_NAME = os.getenv("SOURCE_SHEET_NAME", "Plan_Principal")
SOURCE_RANGE_A1 = os.getenv("SOURCE_RANGE_A1", "B5:BX")
# Destino do timestamp de execução
TIMESTAMP_SPREADSHEET_ID = os.getenv("TIMESTAMP_SPREADSHEET_ID", "1-_lTKT4wSDlJtTXkF1tLHstV9h-S3Yq_2cE8jOIC3kI")
TIMESTAMP_SHEET_NAME = os.getenv("TIMESTAMP_SHEET_NAME", "BD_Config")
TIMESTAMP_CELL = os.getenv("TIMESTAMP_CELL", "C6")
SCOPES = [
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/spreadsheets",
]
# =========================
# CSV - AUMENTA LIMITE
# =========================
def configure_csv_field_limit():
    limit = sys.maxsize
    while True:
        try:
            csv.field_size_limit(limit)
            configured = csv.field_size_limit()
            logging.info(f"Limite do CSV configurado para: {configured}")
            return configured
        except OverflowError:
            limit //= 10
configure_csv_field_limit()
# =========================
# UTILITÁRIOS
# =========================
def cell_has_value(cell: Any) -> bool:
    if cell is None:
        return False
    return str(cell).strip() != ""
def row_has_any_value(row: List[Any]) -> bool:
    return any(cell_has_value(cell) for cell in row)
def remove_fully_blank_rows(values: List[List[Any]]) -> List[List[Any]]:
    return [row for row in values if row_has_any_value(row)]
def filter_rows_where_first_column_has_value(values: List[List[Any]]) -> List[List[Any]]:
    return [row for row in values if cell_has_value(row[0] if row else "")]
def column_letter_to_number(letter: str) -> int:
    result = 0
    for char in letter.upper():
        result = result * 26 + (ord(char) - ord("A") + 1)
    return result
def get_range_width(a1_range: str) -> int:
    match = re.match(r"([A-Z]+)\d*:([A-Z]+)", a1_range.upper())
    if not match:
        raise ValueError(f"Não foi possível calcular a largura do range: {a1_range}")
    start_col = column_letter_to_number(match.group(1))
    end_col = column_letter_to_number(match.group(2))
    return end_col - start_col + 1
def pad_rows_to_width(values: List[List[Any]], width: int) -> List[List[Any]]:
    return [
        (list(row) + [""] * (width - len(row)))[:width]
        for row in values
    ]
# =========================
# ÍNDICES DE FORMATAÇÃO
# =========================
FORMAT_DATE_COLUMNS = [
    column_letter_to_number("A") - 1,
]
FORMAT_NUMBER_COLUMNS = [
    column_letter_to_number(c) - 1
    for c in ["AK", "AL", "AN", "AP", "BP"]
]
FORMAT_DURATION_COLUMNS = [
    column_letter_to_number(c) - 1
    for c in ["BK", "BL", "BM", "BN", "BO"]
]
# =========================
# NORMALIZAÇÃO NUMÉRICA
# =========================
def is_grouped_thousands(value: str, sep: str) -> bool:
    parts = value.split(sep)
    if len(parts) <= 1:
        return False
    if not all(part.isdigit() for part in parts):
        return False
    if not (1 <= len(parts[0]) <= 3):
        return False
    return all(len(part) == 3 for part in parts[1:])
def normalize_numeric_string(value: Any):
    if value is None:
        return ""
    if not isinstance(value, str):
        return value
    original = value
    s = value.strip().replace("\u00A0", " ")
    if s == "":
        return ""
    if s.startswith("'"):
        s = s[1:].strip()
    is_percent = s.endswith("%")
    if is_percent:
        s = s[:-1].strip()
    s = s.replace("R$", "").replace("$", "").strip()
    negative = False
    if s.startswith("(") and s.endswith(")"):
        negative, s = True, s[1:-1].strip()
    if s.startswith("-"):
        negative, s = True, s[1:].strip()
    s = s.replace(" ", "")
    if not re.fullmatch(r"[\d\.,]+", s):
        return original
    if re.fullmatch(r"\d+", s) and len(s) > 1 and s.startswith("0") and not is_percent:
        return original
    if "." in s and "," in s:
        last_dot, last_comma = s.rfind("."), s.rfind(",")
        if last_comma > last_dot:
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        if is_grouped_thousands(s, ","):
            s = s.replace(",", "")
        elif s.count(",") == 1:
            left, right = s.split(",")
            if right.isdigit() and 1 <= len(right) <= 6:
                s = left + "." + right
            else:
                return original
        else:
            return original
    elif "." in s:
        if is_grouped_thousands(s, "."):
            s = s.replace(".", "")
        elif s.count(".") == 1:
            left, right = s.split(".")
            if not (right.isdigit() and 1 <= len(right) <= 6):
                return original
        else:
            return original
    try:
        number = float(s) if "." in s else int(s)
        if negative:
            number = -number
        if is_percent:
            return f"{number}%"
        return number
    except ValueError:
        return original
# =========================
# AUTENTICAÇÃO
# =========================
def get_services():
    creds = load_service_account_credentials(SCOPES)
    drive_service = build("drive", "v3", credentials=creds)
    sheets_service = build("sheets", "v4", credentials=creds)
    return drive_service, sheets_service
# =========================
# GOOGLE DRIVE - LEITURA
# =========================
def list_csv_files_in_folder(drive_service, folder_id: str) -> List[Dict[str, str]]:
    files = []
    page_token = None
    query = f"'{folder_id}' in parents and trashed = false and name contains '.csv'"
    while True:
        response = execute_with_retries(
            drive_service.files().list(
                q=query,
                fields="nextPageToken, files(id, name, mimeType)",
                pageToken=page_token,
                pageSize=1000,
                supportsAllDrives=True,
                includeItemsFromAllDrives=True
            ),
            description="listagem de CSVs no Drive"
        )
        files.extend(f for f in response.get("files", []) if f["name"].lower().endswith(".csv"))
        page_token = response.get("nextPageToken")
        if not page_token:
            break
    files.sort(key=lambda x: x["name"].lower())
    return files
def download_csv_content(drive_service, file_id: str) -> str:
    request = drive_service.files().get_media(fileId=file_id, supportsAllDrives=True)
    buffer = io.BytesIO()
    downloader = MediaIoBaseDownload(buffer, request)
    done = False
    while not done:
        _, done = downloader.next_chunk(num_retries=2)
    raw_content = buffer.getvalue()
    for encoding in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            return raw_content.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw_content.decode("utf-8", errors="replace")
# =========================
# GOOGLE DRIVE - UPLOAD
# =========================
def find_existing_file_in_folder(drive_service, folder_id: str, filename: str) -> str | None:
    query = f"'{folder_id}' in parents and trashed = false and name = '{filename}'"
    response = execute_with_retries(
        drive_service.files().list(
            q=query,
            fields="files(id, name)",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True
        ),
        description=f"busca de arquivo existente '{filename}'"
    )
    files = response.get("files", [])
    return files[0]["id"] if files else None
def get_first_csv_row_raw(existing_content: str) -> str:
    """Extrai a primeira linha do CSV respeitando campos com quebras de linha entre aspas."""
    reader = csv.reader(io.StringIO(existing_content, newline=""), delimiter=";")
    try:
        first_row = next(reader)
    except StopIteration:
        return ""
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter=";", lineterminator="\n")
    writer.writerow(first_row)
    return buf.getvalue().rstrip("\n")
def upload_csv_to_drive(
    drive_service,
    folder_id: str,
    filename: str,
    rows: List[List[Any]]
):
    existing_id = find_existing_file_in_folder(drive_service, folder_id, filename)
    first_line = ""
    if existing_id:
        logging.info(f"Arquivo '{filename}' encontrado. Preservando linha 1...")
        existing_content = download_csv_content(drive_service, existing_id)
        first_line = get_first_csv_row_raw(existing_content)
    buffer = io.StringIO()
    if first_line:
        buffer.write(first_line + "\n")
    writer = csv.writer(buffer, delimiter=";", lineterminator="\n")
    for row in rows:
        writer.writerow([str(cell) if cell is not None else "" for cell in row])
    csv_bytes = buffer.getvalue().encode("utf-8-sig")
    media = MediaIoBaseUpload(io.BytesIO(csv_bytes), mimetype="text/csv", resumable=True)
    if existing_id:
        logging.info(f"Substituindo conteúdo de '{filename}' a partir da linha 2...")
        execute_with_retries(
            drive_service.files().update(
                fileId=existing_id,
                media_body=media,
                supportsAllDrives=True
            ),
            description=f"atualização do arquivo '{filename}'"
        )
    else:
        logging.info(f"Criando novo arquivo '{filename}' na pasta {folder_id}...")
        file_metadata = {
            "name": filename,
            "parents": [folder_id],
            "mimeType": "text/csv"
        }
        execute_with_retries(
            drive_service.files().create(
                body=file_metadata,
                media_body=media,
                fields="id",
                supportsAllDrives=True
            ),
            description=f"criação do arquivo '{filename}'"
        )
    logging.info(f"Arquivo '{filename}' salvo com sucesso.")
# =========================
# CSV / CONSOLIDAÇÃO
# =========================
def detect_csv_dialect(csv_text: str):
    sample = csv_text[:10000]
    try:
        return csv.Sniffer().sniff(sample, delimiters=",;\t|")
    except Exception:
        class SimpleDialect(csv.Dialect):
            delimiter = ","
            quotechar = '"'
            doublequote = True
            skipinitialspace = False
            lineterminator = "\n"
            quoting = csv.QUOTE_MINIMAL
        return SimpleDialect
def parse_csv_text(csv_text: str) -> List[List[str]]:
    dialect = detect_csv_dialect(csv_text)
    reader = csv.reader(io.StringIO(csv_text, newline=""), dialect=dialect)
    return [
        [str(cell) for cell in row]
        for row in reader
        if row_has_any_value(row)
    ]
def normalize_header(header: List[str]) -> List[str]:
    return [str(col).strip().lower() for col in header]
def merge_csvs(file_contents: List[str]) -> List[List[str]]:
    merged_rows: List[List[str]] = []
    first_header_normalized = None
    for content in file_contents:
        rows = parse_csv_text(content)
        if not rows:
            continue
        header_normalized = normalize_header(rows[0])
        data_rows = rows[1:] if len(rows) > 1 else []
        if first_header_normalized is None:
            first_header_normalized = header_normalized
            merged_rows.append(rows[0])
            merged_rows.extend(data_rows)
        elif header_normalized == first_header_normalized:
            merged_rows.extend(data_rows)
        else:
            merged_rows.extend(rows)
    if not merged_rows:
        return []
    max_cols = max(len(row) for row in merged_rows)
    return [row + [""] * (max_cols - len(row)) for row in merged_rows]
# =========================
# GOOGLE SHEETS - LEITURA
# =========================
def get_sheet_range_values(
    sheets_service,
    spreadsheet_id: str,
    sheet_name: str,
    range_a1: str
) -> List[List[Any]]:
    full_range = f"{sheet_name}!{range_a1}"
    response = execute_with_retries(
        sheets_service.spreadsheets().values().get(
            spreadsheetId=spreadsheet_id,
            range=full_range,
            valueRenderOption="FORMATTED_VALUE",
            dateTimeRenderOption="FORMATTED_STRING",
            majorDimension="ROWS"
        ),
        description=f"leitura de {full_range}"
    )
    return response.get("values", [])
def collect_source_sheets_data(
    sheets_service,
    spreadsheet_ids: List[str],
    sheet_name: str,
    range_a1: str
) -> List[List[Any]]:
    all_rows = []
    expected_width = get_range_width(range_a1)
    for spreadsheet_id in spreadsheet_ids:
        try:
            logging.info(f"Lendo {sheet_name}!{range_a1} da planilha {spreadsheet_id}...")
            rows = get_sheet_range_values(sheets_service, spreadsheet_id, sheet_name, range_a1)
            if not rows:
                logging.info(f" - Nenhum dado encontrado em {spreadsheet_id}")
                continue
            rows = pad_rows_to_width(rows, expected_width)
            rows = remove_fully_blank_rows(rows)
            rows = filter_rows_where_first_column_has_value(rows)
            logging.info(f" - {len(rows)} linha(s) aproveitada(s)")
            all_rows.extend(rows)
        except Exception as e:
            logging.warning(f"Erro ao ler {spreadsheet_id}: {e}")
    return all_rows
# =========================
# GOOGLE SHEETS - ESCRITA DE TIMESTAMP
# =========================
def write_execution_timestamp(sheets_service):
    """Grava o timestamp da execução em BD_Config!C6 da planilha de controle."""
    timestamp = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    target_range = f"{TIMESTAMP_SHEET_NAME}!{TIMESTAMP_CELL}"
    logging.info(f"Gravando timestamp '{timestamp}' em {target_range}...")
    execute_with_retries(
        sheets_service.spreadsheets().values().update(
            spreadsheetId=TIMESTAMP_SPREADSHEET_ID,
            range=target_range,
            valueInputOption="USER_ENTERED",
            body={"values": [[timestamp]]}
        ),
        description=f"gravação do timestamp em {target_range}"
    )
    logging.info("Timestamp gravado com sucesso.")
# =========================
# NORMALIZAÇÃO E FORMATAÇÃO
# =========================
def normalize_rows(values: List[List[Any]], skip_first_row: bool = False) -> List[List[Any]]:
    result = []
    for i, row in enumerate(values):
        if skip_first_row and i == 0:
            result.append(row)
        else:
            result.append([normalize_numeric_string(cell) for cell in row])
    return result
def format_date_value(value: Any) -> Any:
    """Extrai apenas dd/mm/yyyy de strings como '30/06/2026 - terça-feira'."""
    if not isinstance(value, str):
        return value
    match = re.match(r"(\d{2}/\d{2}/\d{4})", value.strip())
    return match.group(1) if match else value
def format_number_value(value: Any) -> Any:
    """Converte decimal com ponto para vírgula (padrão brasileiro)."""
    if isinstance(value, float):
        return str(value).replace(".", ",")
    if isinstance(value, int):
        return value
    if isinstance(value, str):
        s = value.strip()
        if re.fullmatch(r"-?\d+\.\d+", s):
            return s.replace(".", ",")
    return value
def apply_column_formats(rows: List[List[Any]]) -> List[List[Any]]:
    """Aplica formatações específicas por coluna, ignorando o cabeçalho (linha 0)."""
    result = []
    for row_idx, row in enumerate(rows):
        if row_idx == 0:
            result.append(row)
            continue
        new_row = list(row)
        for col_idx in FORMAT_DATE_COLUMNS:
            if col_idx < len(new_row):
                new_row[col_idx] = format_date_value(new_row[col_idx])
        for col_idx in FORMAT_NUMBER_COLUMNS:
            if col_idx < len(new_row):
                new_row[col_idx] = format_number_value(new_row[col_idx])
        # Colunas de duração (BK–BO) chegam como "HH:MM:SS" do Sheets — sem transformação
        result.append(new_row)
    return result
def remove_duplicate_rows(rows: List[List[Any]]) -> List[List[Any]]:
    """Remove linhas duplicadas mantendo a primeira ocorrência."""
    seen = set()
    result = []
    for row in rows:
        key = tuple(str(cell) for cell in row)
        if key not in seen:
            seen.add(key)
            result.append(row)
    return result
# =========================
# MAIN
# =========================
def main():
    drive_service, sheets_service = get_services()
    all_rows: List[List[Any]] = []
    # -------------------------------------------------
    # 1) CONSOLIDA CSVs
    # -------------------------------------------------
    logging.info("Listando arquivos CSV na pasta...")
    files = list_csv_files_in_folder(drive_service, FOLDER_ID)
    if files:
        logging.info(f"{len(files)} arquivo(s) CSV encontrado(s):")
        for f in files:
            logging.info(f" - {f['name']}")
        csv_contents = []
        for f in files:
            logging.info(f"Baixando: {f['name']}")
            csv_contents.append(download_csv_content(drive_service, f["id"]))
        logging.info("Mesclando arquivos CSV...")
        merged_csv_data = merge_csvs(csv_contents)
        if merged_csv_data:
            logging.info(f"Linhas dos CSVs antes da limpeza: {len(merged_csv_data)}")
            merged_csv_data = remove_fully_blank_rows(merged_csv_data)
            merged_csv_data = normalize_rows(merged_csv_data, skip_first_row=True)
            logging.info(f"Linhas dos CSVs após limpeza: {len(merged_csv_data)}")
            all_rows.extend(merged_csv_data)
        else:
            logging.info("Nenhum dado útil encontrado nos CSVs.")
    else:
        logging.info("Nenhum arquivo CSV encontrado na pasta.")
    # -------------------------------------------------
    # 2) LÊ PLAN_PRINCIPAL!B5:BX DAS PLANILHAS DE ORIGEM
    # -------------------------------------------------
    logging.info("Coletando dados das planilhas de origem...")
    source_raw_rows = collect_source_sheets_data(
        sheets_service=sheets_service,
        spreadsheet_ids=SOURCE_SPREADSHEET_IDS,
        sheet_name=SOURCE_SHEET_NAME,
        range_a1=SOURCE_RANGE_A1
    )
    if source_raw_rows:
        logging.info(f"Linhas coletadas das planilhas de origem: {len(source_raw_rows)}")
        source_raw_rows = normalize_rows(source_raw_rows, skip_first_row=False)
        source_raw_rows = remove_fully_blank_rows(source_raw_rows)
        logging.info(f"Linhas das planilhas de origem após limpeza: {len(source_raw_rows)}")
        all_rows.extend(source_raw_rows)
    else:
        logging.info("Nenhum dado encontrado nas planilhas de origem.")
    # -------------------------------------------------
    # 3) SALVA COMO CSV NO GOOGLE DRIVE
    # -------------------------------------------------
    if not all_rows:
        logging.info("Nenhum dado para salvar. Encerrando.")
        return
    logging.info("Aplicando formatações de coluna...")
    all_rows = apply_column_formats(all_rows)
    logging.info("Removendo linhas duplicadas...")
    before = len(all_rows)
    all_rows = remove_duplicate_rows(all_rows)
    logging.info(f"Linhas removidas por duplicidade: {before - len(all_rows)}")
    logging.info("Ordenando por coluna A (A-Z)...")
    if all_rows:
        def sort_key(row):
            val = str(row[0]).strip() if row else ""
            try:
                return (0, datetime.strptime(val, "%d/%m/%Y"), "")
            except ValueError:
                return (1, datetime.min, val.lower())
        all_rows = sorted(all_rows, key=sort_key)
    logging.info(f"Total de linhas a salvar: {len(all_rows)}")
    logging.info(f"Fazendo upload de '{DEST_CSV_NAME}' para a pasta {DEST_FOLDER_ID}...")
    upload_csv_to_drive(
        drive_service=drive_service,
        folder_id=DEST_FOLDER_ID,
        filename=DEST_CSV_NAME,
        rows=all_rows
    )
    # -------------------------------------------------
    # 4) GRAVA TIMESTAMP DE EXECUÇÃO
    # -------------------------------------------------
    try:
        write_execution_timestamp(sheets_service)
    except Exception as e:
        logging.warning(f"Falha ao gravar timestamp em {TIMESTAMP_SHEET_NAME}!{TIMESTAMP_CELL}: {e}")
    logging.info("Processo concluído com sucesso.")
if __name__ == "__main__":
    main()
