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

import os
import shutil
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Iterable, List, Optional, Sequence, Tuple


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
        ),
        FieldMapping(
            "UF",
            "W9",
            ["UF"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Nome do Empreendimento"]),
        ),
        FieldMapping(
            "Município",
            "X9",
            ["Município"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Nome do Empreendimento"]),
        ),
        FieldMapping(
            "Endereço do Empreendimento",
            "N12",
            ["Endereço do Empreendimento"],
            search_priority=("down", "right"),
        ),
        FieldMapping(
            "Complemento",
            "U12",
            ["Complemento"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Endereço do Empreendimento"]),
        ),
        FieldMapping(
            "Bairro",
            "W12",
            ["Bairro"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Endereço do Empreendimento"]),
        ),
        FieldMapping(
            "CEP",
            "Z12",
            ["CEP"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Endereço do Empreendimento"]),
        ),
        FieldMapping(
            "Proponente / SPE",
            "N15",
            ["Proponente"],
            search_priority=("down", "right"),
        ),
        FieldMapping(
            "CNPJ Proponente",
            "R15",
            ["CNPJ", "CNPJ/CPF"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Proponente"]),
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
        ),
        FieldMapping(
            "CNPJ Incorporador",
            "R18",
            ["CNPJ"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Incorporador"]),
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
        ),
        FieldMapping(
            "CNPJ Construtora",
            "U21",
            ["CNPJ"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Construtora"]),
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
        ),
        FieldMapping(
            "Responsável Técnico",
            "N24",
            [
                "Responsável Técnico pela Execução",
                "Responsável Técnico pela Execução (Declarado na FRE)"
            ],
            search_priority=("down", "right"),
        ),
        FieldMapping(
            "CPF Responsável Técnico",
            "T24",
            ["CPF"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Responsável Técnico"]),
        ),
        FieldMapping(
            "CREA/CAU",
            "V24",
            ["CREA", "CREA/CAU"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Responsável Técnico"]),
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
        ),
        FieldMapping(
            "Telefone Contato Principal",
            "V27",
            ["Telefone"],
            search_priority=("down", "right"),
            context=ContextRequirement("row", ["Nome para contato PRINCIPAL"]),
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
        if value is None:
            print(
                f"Não foi possível localizar '{mapping.description}'. {status}."
            )
            manual = input(
                "Informe o valor manualmente (ou deixe vazio para manter em branco): "
            ).strip()
            if manual:
                value = manual
                status = "informado manualmente"
                origin_cell = "informado pelo usuário"
            else:
                status = status or "não encontrado"
        else:
            print(
                f"{mapping.description}: '{value}' (origem {origin_cell or 'desconhecida'})"
            )
        results.append(
            MappingResult(mapping=mapping, value=value, source_cell=origin_cell, status=status)
        )

    if not any(result.value for result in results):
        print("Nenhum valor foi capturado. Encerrando sem alterações.")
        return

    print("\nResumo dos valores a copiar:")
    for result in results:
        display_value = result.value or "<vazio>"
        origin = result.source_cell or "não localizado"
        print(f"- {result.mapping.description}: {display_value} (origem: {origin})")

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
