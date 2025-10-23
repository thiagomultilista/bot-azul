#!/usr/bin/env python3
"""Copiador de campos entre planilhas FRE e LAE.

Este script auxilia na transferência de informações da aba ``FRE`` de uma
planilha de origem para a aba ``0_IDENTIFICAÇÃO`` de uma planilha de destino
seguindo o mapeamento de campos utilizado pelo LAE.

Requer as bibliotecas ``openpyxl`` (para leitura/gravação de arquivos
``.xlsx/.xlsm``) e ``xlrd`` (para leitura de arquivos ``.xls``). Recomenda-se
instalar o ``xlrd`` na versão ``1.2.0`` para garantir suporte ao formato
``.xls``.
"""

from __future__ import annotations

import shutil
import unicodedata
import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import List, Optional, Sequence, Tuple
import warnings


warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")


@dataclass
class ContextRequirement:
    axis: str  # "row" ou "column"
    labels: Sequence[str]


@dataclass
class FieldMapping:
    description: str
    dest_cell: str
    label_variants: Sequence[str]
    search_priority: Sequence[str] = ("down", "right")
    context: Optional[ContextRequirement] = None
    default_sources: Sequence[str] = ()


@dataclass
class MappingResult:
    mapping: FieldMapping
    value: Optional[str]
    source_cell: Optional[str]
    status: str


class SheetData:
    """Representa os valores de uma planilha como matriz bidimensional."""

    def __init__(self, values: List[List[object]]):
        self.values = values
        self.nrows = len(values)
        self.ncols = max((len(row) for row in values), default=0)

    def get(self, row: int, col: int) -> Optional[object]:
        if row < 0 or col < 0:
            return None
        if row >= self.nrows:
            return None
        row_values = self.values[row]
        if col >= len(row_values):
            return None
        return row_values[col]


class WorkbookReader:
    """Leitor simplificado responsável por abrir planilhas de origem."""

    def __init__(self, path: Path):
        self.path = path
        ext = path.suffix.lower()
        if ext == ".xls":
            try:
                import xlrd  # type: ignore
            except ImportError as exc:  # pragma: no cover - dependência opcional
                raise SystemExit(
                    "Dependência ausente: instale xlrd==1.2.0 para ler "
                    "arquivos .xls"
                ) from exc
            self._mode = "xlrd"
            self._workbook = xlrd.open_workbook(path)  # type: ignore[attr-defined]
            self.sheet_names = list(self._workbook.sheet_names())
        else:
            try:
                from openpyxl import load_workbook  # type: ignore
            except ImportError as exc:  # pragma: no cover - dependência obrigatória
                raise SystemExit(
                    "Dependência ausente: instale openpyxl para manipular "
                    "arquivos .xlsx/.xlsm"
                ) from exc
            self._mode = "openpyxl"
            self._openpyxl_loader = load_workbook
            self._workbook = load_workbook(path, data_only=True, read_only=True)
            self.sheet_names = list(self._workbook.sheetnames)

    def load_sheet(self, sheet_name: str) -> SheetData:
        if self._mode == "xlrd":
            sheet = self._workbook.sheet_by_name(sheet_name)
            values: List[List[object]] = []
            for row_idx in range(sheet.nrows):
                row_values: List[object] = []
                for col_idx in range(sheet.ncols):
                    cell = sheet.cell(row_idx, col_idx)
                    row_values.append(cell.value)
                values.append(row_values)
            return SheetData(values)

        # modo openpyxl
        sheet = self._workbook[sheet_name]
        values = []
        for row in sheet.iter_rows(values_only=True):
            values.append(list(row))
        return SheetData(values)


def list_excel_files(base_dir: Path) -> List[Path]:
    allowed = {".xls", ".xlsx", ".xlsm"}
    return sorted(
        [item for item in base_dir.iterdir() if item.suffix.lower() in allowed]
    )


def prompt_index(files: Sequence[Path], prompt: str) -> Path:
    while True:
        raw = input(prompt).strip()
        if not raw:
            print("Entrada vazia, tente novamente.")
            continue
        if not raw.isdigit():
            print("Informe apenas números correspondentes à lista.")
            continue
        idx = int(raw)
        if 1 <= idx <= len(files):
            return files[idx - 1]
        print("Índice fora do intervalo, tente novamente.")


def select_sheet(reader: WorkbookReader, default_name: str, prompt: str) -> str:
    if default_name in reader.sheet_names:
        return default_name

    print(f"Aba padrão '{default_name}' não encontrada. Abas disponíveis:")
    for idx, name in enumerate(reader.sheet_names, 1):
        print(f"  [{idx}] {name}")
    while True:
        choice = input(prompt).strip()
        if not choice:
            print("Entrada vazia, tente novamente.")
            continue
        if choice.isdigit():
            idx = int(choice)
            if 1 <= idx <= len(reader.sheet_names):
                return reader.sheet_names[idx - 1]
            print("Índice fora do intervalo.")
            continue
        if choice in reader.sheet_names:
            return choice
        print("Nome de aba inválido, tente novamente.")


def normalize(text: str) -> str:
    text = unicodedata.normalize("NFD", text).strip().lower()
    return "".join(ch for ch in text if unicodedata.category(ch) != "Mn")


def index_to_a1(row: int, col: int) -> str:
    col_number = col + 1
    label = ""
    while col_number > 0:
        col_number, remainder = divmod(col_number - 1, 26)
        label = chr(65 + remainder) + label
    return f"{label}{row + 1}"


def a1_to_index(cell_ref: str) -> Optional[Tuple[int, int]]:
    """Converte uma referência estilo A1 em índices baseados em zero."""

    match = re.fullmatch(r"([A-Za-z]+)([0-9]+)", cell_ref.strip())
    if not match:
        return None

    col_letters, row_digits = match.groups()
    col_letters = col_letters.upper()
    col_number = 0
    for char in col_letters:
        col_number = col_number * 26 + (ord(char) - 64)
    row_index = int(row_digits) - 1
    col_index = col_number - 1
    if row_index < 0 or col_index < 0:
        return None
    return row_index, col_index


def value_is_present(value: object) -> bool:
    if value is None:
        return False
    if isinstance(value, str):
        return bool(value.strip())
    return True


def clean_value(value: object) -> Optional[str]:
    if value is None:
        return None
    if isinstance(value, str):
        stripped = value.strip()
        return stripped or None
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value)
    if isinstance(value, (int,)):  # pragma: no cover - comportamento trivial
        return str(value)
    return str(value)


def manual_input_to_value(
    manual_input: str, sheet: SheetData
) -> Tuple[Optional[str], Optional[str], str]:
    """Interpreta entrada manual como referência de célula quando possível."""

    manual_input = manual_input.strip()
    if not manual_input:
        return None, None, "mantido vazio"

    coord = a1_to_index(manual_input)
    if coord is not None:
        row, col = coord
        value = sheet.get(row, col)
        cleaned = clean_value(value)
        if cleaned is not None:
            return cleaned, manual_input.upper(), "obtido por referência manual"
        return None, manual_input.upper(), "célula informada está vazia"

    return manual_input, None, "informado manualmente"


def fetch_from_default_sources(
    sheet: SheetData, mapping: FieldMapping
) -> Tuple[Optional[str], Optional[str], str]:
    for ref in mapping.default_sources:
        coord = a1_to_index(ref)
        if coord is None:
            continue
        row, col = coord
        value = sheet.get(row, col)
        if value_is_present(value):
            return clean_value(value), ref.upper(), "obtido da célula padrão"
    return None, None, "não encontrado"


def confirm_or_adjust_value(
    mapping: FieldMapping,
    value: Optional[str],
    origin_cell: Optional[str],
    status: str,
    sheet: SheetData,
) -> Tuple[Optional[str], Optional[str], str]:
    status_notified = False

    while True:
        if status and status not in {
            "ok",
            "mantido",
            "obtido da célula padrão",
            "informado manualmente",
            "obtido por referência manual",
        } and not status_notified:
            print(f"Aviso para '{mapping.description}': {status}.")
            status_notified = True

        display_value = value if value is not None else "<vazio>"
        origin_display = origin_cell or "não localizado"

        if value is None:
            prompt = (
                f"{mapping.description}: nenhum valor detectado. "
                "Informe uma célula/valor (ou pressione Enter para manter vazio): "
            )
        else:
            prompt = (
                f"{mapping.description}: '{display_value}' (origem {origin_display}). "
                "Pressione Enter para manter ou informe nova célula/valor: "
            )

        user_input = input(prompt)
        if not user_input.strip():
            return value, origin_cell, status or "mantido"

        manual_value, manual_origin, manual_status = manual_input_to_value(
            user_input, sheet
        )

        if manual_value is None and manual_origin is not None:
            print(
                f"  -> A célula {manual_origin} está vazia. Tente outra referência ou digite um valor."
            )
            status = manual_status
            continue

        if manual_value is None and manual_origin is None:
            print("  -> Mantendo valor atual.")
            status = manual_status
            continue

        new_origin = manual_origin if manual_origin is not None else "informado pelo usuário"
        print(f"  -> Valor atualizado para '{manual_value}' ({new_origin}).")
        return manual_value, new_origin, manual_status


def print_summary(results: Sequence[MappingResult]) -> None:
    for result in results:
        display_value = result.value or "<vazio>"
        origin = result.source_cell or "não localizado"
        status_note = ""
        status = (result.status or "").strip().lower()
        if status and status not in {
            "ok",
            "mantido",
            "obtido da célula padrão",
            "informado manualmente",
            "obtido por referência manual",
        }:
            status_note = f" [status: {result.status}]"
        print(
            f"- {result.mapping.description}: {display_value} (origem: {origin}){status_note}"
        )


def context_matches(sheet: SheetData, row: int, col: int, context: ContextRequirement) -> bool:
    labels_norm = [normalize(label) for label in context.labels]
    if context.axis == "row":
        row_values = sheet.values[row] if row < sheet.nrows else []
        for cell in row_values:
            if isinstance(cell, str):
                norm_cell = normalize(cell)
                if any(label in norm_cell for label in labels_norm):
                    return True
        return False

    if context.axis == "column":
        for r in range(sheet.nrows):
            cell = sheet.get(r, col)
            if isinstance(cell, str):
                norm_cell = normalize(cell)
                if any(label in norm_cell for label in labels_norm):
                    return True
        return False

    raise ValueError(f"Axis desconhecido: {context.axis}")


def find_label_cell(sheet: SheetData, mapping: FieldMapping) -> Optional[Tuple[int, int]]:
    labels_norm = [normalize(label) for label in mapping.label_variants]
    for row in range(sheet.nrows):
        row_values = sheet.values[row]
        for col, cell in enumerate(row_values):
            if not isinstance(cell, str):
                continue
            norm_cell = normalize(cell)
            if any(label in norm_cell for label in labels_norm):
                if mapping.context and not context_matches(sheet, row, col, mapping.context):
                    continue
                return row, col
    return None


def extract_adjacent_value(
    sheet: SheetData,
    row: int,
    col: int,
    priority: Sequence[str],
    max_offset: int = 5,
) -> Tuple[Optional[str], Optional[str]]:
    for direction in priority:
        if direction == "right":
            for offset in range(1, max_offset + 1):
                candidate = sheet.get(row, col + offset)
                if value_is_present(candidate):
                    return clean_value(candidate), index_to_a1(row, col + offset)
        elif direction == "down":
            for offset in range(1, max_offset + 1):
                candidate = sheet.get(row + offset, col)
                if value_is_present(candidate):
                    return clean_value(candidate), index_to_a1(row + offset, col)
        else:  # pragma: no cover - segurança para direções inesperadas
            raise ValueError(f"Direção desconhecida: {direction}")
    return None, None


def resolve_mapping(sheet: SheetData, mapping: FieldMapping) -> Tuple[Optional[str], Optional[str], str]:
    position = find_label_cell(sheet, mapping)
    if position is None:
        return None, None, "rótulo não encontrado"

    row, col = position
    value, source_cell = extract_adjacent_value(sheet, row, col, mapping.search_priority)
    if value is None:
        return None, index_to_a1(row, col), "valor não localizado"
    return value, source_cell, "ok"


def create_backup(dest_path: Path) -> Path:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_name = f"{dest_path.stem}_backup_{timestamp}{dest_path.suffix}"
    backup_path = dest_path.with_name(backup_name)
    shutil.copy2(dest_path, backup_path)
    return backup_path


def save_to_destination(dest_path: Path, updates: Sequence[MappingResult]) -> None:
    try:
        from openpyxl import load_workbook  # type: ignore
    except ImportError as exc:  # pragma: no cover - dependência obrigatória
        raise SystemExit(
            "Dependência ausente: instale openpyxl para manipular arquivos .xlsx/.xlsm"
        ) from exc

    keep_vba = dest_path.suffix.lower() == ".xlsm"
    workbook = load_workbook(dest_path, keep_vba=keep_vba)
    if "0_IDENTIFICAÇÃO" not in workbook.sheetnames:
        raise SystemExit("A aba '0_IDENTIFICAÇÃO' não foi encontrada na planilha destino.")

    sheet = workbook["0_IDENTIFICAÇÃO"]
    for result in updates:
        if result.value is None:
            continue
        sheet[result.mapping.dest_cell] = result.value

    workbook.save(dest_path)


def build_mappings() -> List[FieldMapping]:
    return [
        FieldMapping(
            "Nome do Empreendimento",
            "N9",
            ["Nome do Empreendimento"],
            search_priority=("down", "right"),
            default_sources=("B7",),
        ),
        FieldMapping(
            "UF",
            "W9",
            ["UF"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Nome do Empreendimento"]),
            default_sources=("J13",),
        ),
        FieldMapping(
            "Município",
            "X9",
            ["Município"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Nome do Empreendimento"]),
            default_sources=("F13",),
        ),
        FieldMapping(
            "Endereço do Empreendimento",
            "N12",
            ["Endereço do Empreendimento"],
            search_priority=("down", "right"),
            default_sources=("B10",),
        ),
        FieldMapping(
            "Complemento",
            "U12",
            ["Complemento"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Endereço do Empreendimento"]),
            default_sources=("J10",),
        ),
        FieldMapping(
            "Bairro",
            "W12",
            ["Bairro"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Endereço do Empreendimento"]),
            default_sources=("B13",),
        ),
        FieldMapping(
            "CEP",
            "Z12",
            ["CEP"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Endereço do Empreendimento"]),
            default_sources=("L13",),
        ),
        FieldMapping(
            "Proponente / SPE",
            "N15",
            ["Proponente"],
            search_priority=("down", "right"),
            default_sources=("B16",),
        ),
        FieldMapping(
            "CNPJ Proponente",
            "R15",
            ["CNPJ", "CNPJ/CPF"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Proponente"]),
            default_sources=("J16",),
        ),
        FieldMapping(
            "Responsável Proponente",
            "T15",
            ["Responsável"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Proponente"]),
        ),
        FieldMapping(
            "Cargo/Função Proponente",
            "W15",
            ["Cargo", "Cargo/Função"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Proponente"]),
        ),
        FieldMapping(
            "Telefone Proponente",
            "X15",
            ["Telefone", "Telefone/WhatsApp"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Proponente"]),
        ),
        FieldMapping(
            "E-mail Proponente",
            "Y15",
            ["E-mail", "Email"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Proponente"]),
        ),
        FieldMapping(
            "Incorporador",
            "N18",
            ["Incorporador"],
            search_priority=("down", "right"),
            default_sources=("B25",),
        ),
        FieldMapping(
            "CNPJ Incorporador",
            "R18",
            ["CNPJ"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Incorporador"]),
            default_sources=("J25",),
        ),
        FieldMapping(
            "Responsável Incorporador",
            "T18",
            ["Responsável"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Incorporador"]),
        ),
        FieldMapping(
            "Cargo/Função Incorporador",
            "W18",
            ["Cargo", "Cargo/Função"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Incorporador"]),
        ),
        FieldMapping(
            "Telefone Incorporador",
            "X18",
            ["Telefone", "Telefone/WhatsApp"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Incorporador"]),
        ),
        FieldMapping(
            "E-mail Incorporador",
            "Y18",
            ["E-mail", "Email"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Incorporador"]),
        ),
        FieldMapping(
            "Construtora",
            "N21",
            ["Construtora"],
            search_priority=("down", "right"),
            default_sources=("B19",),
        ),
        FieldMapping(
            "CNPJ Construtora",
            "U21",
            ["CNPJ"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Construtora"]),
            default_sources=("J19",),
        ),
        FieldMapping(
            "NDT",
            "W21",
            ["NDT"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Construtora"]),
        ),
        FieldMapping(
            "Data Validade NDT",
            "X21",
            ["Data Validade NDT"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Construtora"]),
        ),
        FieldMapping(
            "E-mail Construtora",
            "Y21",
            ["E-mail", "Email"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Construtora"]),
            default_sources=("J31",),
        ),
        FieldMapping(
            "Responsável Técnico",
            "N24",
            [
                "Responsável Técnico pela Execução",
                "Responsável Técnico pela Execução (Declarado na FRE)"
            ],
            search_priority=("down", "right"),
            default_sources=("B22",),
        ),
        FieldMapping(
            "CPF Responsável Técnico",
            "T24",
            ["CPF"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Responsável Técnico"]),
            default_sources=("J22",),
        ),
        FieldMapping(
            "CREA/CAU",
            "V24",
            ["CREA", "CREA/CAU"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Responsável Técnico"]),
            default_sources=("G22",),
        ),
        FieldMapping(
            "Telefone Responsável Técnico",
            "X24",
            ["Telefone", "Telefone/WhatsApp"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Responsável Técnico"]),
        ),
        FieldMapping(
            "E-mail Responsável Técnico",
            "Y24",
            ["E-mail", "Email"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Responsável Técnico"]),
        ),
        FieldMapping(
            "Nome Contato Principal",
            "N27",
            ["Nome para contato PRINCIPAL"],
            search_priority=("down", "right"),
            default_sources=("B31",),
        ),
        FieldMapping(
            "Telefone Contato Principal",
            "V27",
            ["Telefone"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Nome para contato PRINCIPAL"]),
            default_sources=("G31",),
        ),
        FieldMapping(
            "WhatsApp Contato Principal",
            "X27",
            ["WhatsApp"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Nome para contato PRINCIPAL"]),
        ),
        FieldMapping(
            "E-mail Contato Principal",
            "Y27",
            ["E-mail", "Email"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Nome para contato PRINCIPAL"]),
        ),
        FieldMapping(
            "Nome Contato Local",
            "N30",
            ["Nome para contato LOCAL"],
            search_priority=("down", "right"),
        ),
        FieldMapping(
            "Telefone Contato Local",
            "V30",
            ["Telefone"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Nome para contato LOCAL"]),
        ),
        FieldMapping(
            "WhatsApp Contato Local",
            "X30",
            ["WhatsApp"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Nome para contato LOCAL"]),
        ),
        FieldMapping(
            "E-mail Contato Local",
            "Y30",
            ["E-mail", "Email"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Nome para contato LOCAL"]),
        ),
    ]


def main() -> None:
    base_dir = Path.cwd()
    files = list_excel_files(base_dir)
    if not files:
        print("Nenhum arquivo .xls/.xlsx/.xlsm encontrado no diretório atual.")
        return

    print("Arquivos encontrados:")
    for idx, file in enumerate(files, 1):
        print(f"  [{idx}] {file.name}")

    source_path = prompt_index(files, "Informe o número da planilha FONTE: ")
    remaining = [file for file in files if file != source_path]
    if not remaining:
        print("Não há outra planilha para utilizar como destino.")
        return

    print("\nSelecione a planilha DESTINO entre as restantes:")
    for idx, file in enumerate(remaining, 1):
        print(f"  [{idx}] {file.name}")
    dest_path = prompt_index(remaining, "Informe o número da planilha DESTINO: ")

    print("\nLendo planilha de origem...")
    reader = WorkbookReader(source_path)
    source_sheet_name = select_sheet(
        reader,
        "FRE",
        "Digite o número ou o nome da aba a usar como origem: ",
    )
    source_sheet = reader.load_sheet(source_sheet_name)

    mappings = build_mappings()
    results: List[MappingResult] = []

    for mapping in mappings:
        value, origin_cell, status = resolve_mapping(source_sheet, mapping)

        if value is None and mapping.default_sources:
            default_value, default_origin, default_status = fetch_from_default_sources(
                source_sheet, mapping
            )
            if default_value is not None:
                value = default_value
                origin_cell = default_origin
                status = default_status

        results.append(
            MappingResult(mapping=mapping, value=value, source_cell=origin_cell, status=status)
        )

    print("\nResumo inicial dos valores detectados:")
    print_summary(results)

    review = input("\nDeseja revisar campos manualmente? (s/N): ").strip().lower()
    if review == "s":
        for result in results:
            value, origin_cell, status = confirm_or_adjust_value(
                result.mapping,
                result.value,
                result.source_cell,
                result.status,
                source_sheet,
            )
            result.value = value
            result.source_cell = origin_cell
            result.status = status

        print("\nResumo atualizado dos valores:")
        print_summary(results)

    if not any(result.value for result in results):
        print("Nenhum valor foi definido. Encerrando sem alterações.")
        return

    confirmation = input("\nConfirmar transferência para a planilha destino? (s/N): ").strip().lower()
    if confirmation != "s":
        print("Operação cancelada pelo usuário. Nenhum arquivo foi alterado.")
        return

    print("Criando backup da planilha destino...")
    backup_path = create_backup(dest_path)
    print(f"Backup salvo em: {backup_path.name}")

    print("Gravando valores na planilha destino...")
    save_to_destination(dest_path, results)
    print("Concluído com sucesso!")


if __name__ == "__main__":  # pragma: no cover - execução direta
    main()
