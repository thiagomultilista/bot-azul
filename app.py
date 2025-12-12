import io
import os
import shutil
import tempfile
from pathlib import Path
from typing import List, Optional

import streamlit as st

# Reutilize sua lógica do copiador.py
# Certifique-se de que este app.py está na MESMA pasta do copiador.py
from copiador import (
    WorkbookReader,
    SheetData,
    build_mappings,
    resolve_mapping,
    fetch_from_default_sources,
    MappingResult,
    manual_input_to_value,
)

st.set_page_config(page_title="Copiador FRE → LAE (Web)", layout="wide")
st.title("Copiador FRE → LAE (Web)")
st.caption("Versão local em Streamlit – arraste e solte as planilhas, detecte e edite os campos, e baixe a planilha destino atualizada.")

ALLOWED_EXT = (".xls", ".xlsx", ".xlsm")

# --- Helpers ---

def _save_upload_to_temp(uploaded_file) -> Path:
    """Salva o arquivo enviado (Uploader) em um caminho temporário e retorna o Path."""
    suffix = Path(uploaded_file.name).suffix.lower()
    if suffix not in ALLOWED_EXT:
        raise ValueError("Extensão não suportada. Use .xls, .xlsx ou .xlsm")
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
    tmp.write(uploaded_file.getvalue())
    tmp.flush()
    tmp.close()
    return Path(tmp.name)


def _load_sheet_from_upload(uploaded_file, sheet_name_default: Optional[str] = None):
    """Devolve (reader, sheet_names, sheet_selected, sheet_data, sheet_path)"""
    tmp_path = _save_upload_to_temp(uploaded_file)
    reader = WorkbookReader(tmp_path)
    sheet_names = reader.sheet_names
    # Seleciona automaticamente FRE se existir
    sheet_selected = sheet_name_default if sheet_name_default in sheet_names else ("FRE" if "FRE" in sheet_names else sheet_names[0])
    sheet_data = reader.load_sheet(sheet_selected)
    return reader, sheet_names, sheet_selected, sheet_data, tmp_path


def _build_results(sheet: SheetData) -> List[MappingResult]:
    results: List[MappingResult] = []
    for mapping in build_mappings():
        value, origin_cell, status = resolve_mapping(sheet, mapping)
        if value is None and mapping.default_sources:
            default_value, default_origin, default_status = fetch_from_default_sources(sheet, mapping)
            if default_value is not None:
                value, origin_cell, status = default_value, default_origin, default_status
        results.append(MappingResult(mapping=mapping, value=value, source_cell=origin_cell, status=status))
    return results


def _results_to_table(results: List[MappingResult]):
    """Converte MappingResult em tabela editável (list of dicts)."""
    rows = []
    for res in results:
        rows.append({
            "Campo (LAE)": res.mapping.description,
            "Valor (editável)": res.value or "",
            "Origem": res.source_cell or "",
            "Status": res.status or "",
        })
    return rows


def _apply_table_back(results: List[MappingResult], table_rows) -> List[MappingResult]:
    """Atualiza os results com os valores editados; interpreta A1 quando possível."""
    # results e table_rows têm a mesma ordem
    updated: List[MappingResult] = []
    for res, row in zip(results, table_rows):
        text = (row.get("Valor (editável)") or "").strip()
        if text == "":
            res.value = None
            res.status = "mantido vazio"
            updated.append(res)
            continue
        val, origin, st = manual_input_to_value(text, st.session_state["source_sheet"])  # usa planilha fonte atual
        if val is None and origin is not None:
            # referência A1 vazia – mantém vazio mas registra origem/status
            res.value = None
            res.source_cell = origin
            res.status = st
        else:
            res.value = val
            res.source_cell = origin if origin is not None else "informado pelo usuário"
            res.status = st
        updated.append(res)
    return updated


def _save_to_destination_temp(dest_upload, updates: List[MappingResult]) -> tuple[Path, bytes, bytes]:
    """Grava updates em uma cópia temporária da planilha destino.
    Retorna (path_final, backup_bytes, final_bytes)."""
    suffix = Path(dest_upload.name).suffix.lower()
    temp_dest = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
    temp_dest.write(dest_upload.getvalue())
    temp_dest.flush(); temp_dest.close()

    # backup (bytes) antes de alterar
    with open(temp_dest.name, "rb") as f:
        backup_bytes = f.read()

    # Agora grava usando a função existente save_to_destination que espera Path
    from copiador import save_to_destination  # import tardio para evitar custo inicial
    save_to_destination(Path(temp_dest.name), updates)

    with open(temp_dest.name, "rb") as f:
        final_bytes = f.read()

    return Path(temp_dest.name), backup_bytes, final_bytes


# --- UI ---

with st.sidebar:
    st.header("Arquivos")
    src = st.file_uploader("Planilha FONTE (FRE)", type=["xls", "xlsx", "xlsm"], key="src")
    dst = st.file_uploader("Planilha DESTINO (LAE)", type=["xls", "xlsx", "xlsm"], key="dst")

    st.markdown("---")
    sheet_placeholder = st.empty()
    btn_detect = st.button("🔎 Detectar campos", use_container_width=True, disabled=(not src))

# Estado global simples
if "source_reader" not in st.session_state:
    st.session_state.update({
        "source_reader": None,
        "source_sheet": None,
        "source_sheet_name": None,
        "source_path": None,
        "results": None,
        "table_rows": None,
    })

col1, col2 = st.columns(2)

with col1:
    st.subheader("1) Fonte (FRE)")
    if src:
        # se ainda não carregado ou arquivo mudou
        if (st.session_state.get("_src_name") != src.name) or (st.session_state.get("source_reader") is None):
            try:
                reader, sheet_names, sheet_selected, sheet_data, src_path = _load_sheet_from_upload(src)
                st.session_state["source_reader"] = reader
                st.session_state["source_sheet"] = sheet_data
                st.session_state["source_sheet_name"] = sheet_selected
                st.session_state["source_path"] = src_path
                st.session_state["_src_name"] = src.name
            except Exception as e:
                st.error(f"Falha ao abrir FONTE: {e}")
        if st.session_state["source_reader"] is not None:
            sheet_names = st.session_state["source_reader"].sheet_names
            selection = st.selectbox("Aba de origem", options=sheet_names, index=sheet_names.index(st.session_state["source_sheet_name"]))
            if selection != st.session_state["source_sheet_name"]:
                st.session_state["source_sheet_name"] = selection
                st.session_state["source_sheet"] = st.session_state["source_reader"].load_sheet(selection)
            st.success(f"FONTE carregada: {src.name}")
    else:
        st.info("Envie a planilha FONTE (FRE) na barra lateral.")

with col2:
    st.subheader("2) Destino (LAE)")
    if dst:
        st.success(f"DESTINO pronto: {dst.name}")
    else:
        st.info("Envie a planilha DESTINO (LAE) na barra lateral.")

# Detectar
if btn_detect and st.session_state.get("source_sheet") is not None:
    try:
        st.session_state["results"] = _build_results(st.session_state["source_sheet"])
        st.session_state["table_rows"] = _results_to_table(st.session_state["results"])
        st.toast("Mapeamento concluído!", icon="✅")
    except Exception as e:
        st.error(f"Falha ao detectar campos: {e}")

st.markdown("---")

if st.session_state.get("results") is not None:
    st.subheader("3) Revise e edite os valores")
    edited = st.data_editor(
        st.session_state["table_rows"],
        use_container_width=True,
        num_rows="fixed",
        hide_index=True,
        column_config={
            "Campo (LAE)": st.column_config.Column(disabled=True),
            "Origem": st.column_config.Column(disabled=True),
            "Status": st.column_config.Column(disabled=True),
        },
        key="editor",
    )
    st.caption("Dica: você pode digitar uma referência de célula (ex.: B7) no campo 'Valor (editável)'.")

    # Aplicar alterações de volta à estrutura de resultados
    try:
        st.session_state["results"] = _apply_table_back(st.session_state["results"], edited)
    except Exception as e:
        st.warning(f"Não foi possível aplicar todas as edições: {e}")

    st.subheader("4) Salvar e baixar")
    left, right = st.columns([1, 1])

    if dst is None:
        st.info("Envie uma planilha DESTINO (LAE) para salvar as alterações.")
    else:
        if st.button("💾 Gravar na planilha DESTINO", type="primary"):
            try:
                temp_path, backup_bytes, final_bytes = _save_to_destination_temp(dst, st.session_state["results"])
                st.success("Planilha gravada com sucesso! Baixe os arquivos abaixo.")
                st.download_button("⬇️ Baixar planilha atualizada", data=final_bytes, file_name=Path(dst.name).name)
                st.download_button("⬇️ Baixar backup (antes da gravação)", data=backup_bytes, file_name=f"backup_{Path(dst.name).name}")
            except Exception as e:
                st.error(f"Falha ao salvar no DESTINO: {e}")

st.markdown("---")
st.caption("© Copiador FRE → LAE – App local em Streamlit. Nenhum arquivo é enviado para servidores externos.")
