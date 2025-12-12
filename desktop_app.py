#!/usr/bin/env python3
"""Copiador FRE → LAE - Versão Desktop com CustomTkinter.

Interface moderna para copiar campos entre planilhas FRE e LAE.
Pode ser empacotado como executável standalone com PyInstaller.
"""

import sys
from pathlib import Path
from typing import List, Optional

import customtkinter as ctk
from tkinter import filedialog, messagebox

# Importa a lógica do copiador existente
from copiador import (
    WorkbookReader,
    SheetData,
    FieldMapping,
    MappingResult,
    build_mappings,
    resolve_mapping,
    fetch_from_default_sources,
    manual_input_to_value,
    create_backup,
    save_to_destination,
)

# Configuração do tema
ctk.set_appearance_mode("system")  # "light", "dark", ou "system"
ctk.set_default_color_theme("blue")


class ScrollableResultsFrame(ctk.CTkScrollableFrame):
    """Frame rolável para exibir e editar os resultados do mapeamento."""

    def __init__(self, master, **kwargs):
        super().__init__(master, **kwargs)
        self.grid_columnconfigure(1, weight=1)
        self.entries: List[ctk.CTkEntry] = []
        self.results: List[MappingResult] = []

    def clear(self):
        """Remove todos os widgets do frame."""
        for widget in self.winfo_children():
            widget.destroy()
        self.entries = []
        self.results = []

    def populate(self, results: List[MappingResult]):
        """Popula o frame com os resultados do mapeamento."""
        self.clear()
        self.results = results

        # Cabeçalhos
        headers = ["Campo (LAE)", "Valor", "Origem", "Status"]
        for col, header in enumerate(headers):
            label = ctk.CTkLabel(
                self,
                text=header,
                font=ctk.CTkFont(size=13, weight="bold"),
                anchor="w",
            )
            label.grid(row=0, column=col, padx=8, pady=(8, 12), sticky="w")

        # Dados
        for row_idx, res in enumerate(results, start=1):
            # Campo
            field_label = ctk.CTkLabel(
                self,
                text=res.mapping.description,
                anchor="w",
                wraplength=200,
            )
            field_label.grid(row=row_idx, column=0, padx=8, pady=4, sticky="w")

            # Valor (editável)
            entry = ctk.CTkEntry(self, width=200)
            entry.insert(0, res.value or "")
            entry.grid(row=row_idx, column=1, padx=8, pady=4, sticky="ew")
            self.entries.append(entry)

            # Origem
            origin_label = ctk.CTkLabel(
                self,
                text=res.source_cell or "-",
                anchor="w",
                text_color="gray",
            )
            origin_label.grid(row=row_idx, column=2, padx=8, pady=4, sticky="w")

            # Status
            status_color = self._get_status_color(res.status)
            status_label = ctk.CTkLabel(
                self,
                text=res.status or "-",
                anchor="w",
                text_color=status_color,
            )
            status_label.grid(row=row_idx, column=3, padx=8, pady=4, sticky="w")

    def _get_status_color(self, status: Optional[str]) -> str:
        """Retorna a cor baseada no status."""
        if not status:
            return "gray"
        status_lower = status.lower()
        if status_lower == "ok" or "obtido" in status_lower:
            return "green"
        if "não encontrado" in status_lower or "não localizado" in status_lower:
            return "orange"
        return "gray"

    def get_updated_results(self, sheet: SheetData) -> List[MappingResult]:
        """Retorna os resultados atualizados com os valores editados."""
        updated = []
        for res, entry in zip(self.results, self.entries):
            text = entry.get().strip()
            if text == "":
                res.value = None
                res.status = "mantido vazio"
            else:
                val, origin, status = manual_input_to_value(text, sheet)
                if val is None and origin is not None:
                    res.value = None
                    res.source_cell = origin
                    res.status = status
                else:
                    res.value = val
                    res.source_cell = origin if origin else "informado pelo usuário"
                    res.status = status
            updated.append(res)
        return updated


class App(ctk.CTk):
    """Aplicação principal do Copiador FRE → LAE."""

    def __init__(self):
        super().__init__()

        self.title("Copiador FRE → LAE")
        self.geometry("950x700")
        self.minsize(800, 600)

        # Estado
        self.source_path: Optional[Path] = None
        self.dest_path: Optional[Path] = None
        self.reader: Optional[WorkbookReader] = None
        self.sheet: Optional[SheetData] = None
        self.sheet_name: Optional[str] = None

        self._create_widgets()

    def _create_widgets(self):
        """Cria todos os widgets da interface."""
        # Container principal
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        # === Seção 1: Seleção de arquivos ===
        files_frame = ctk.CTkFrame(self)
        files_frame.grid(row=0, column=0, padx=16, pady=(16, 8), sticky="ew")
        files_frame.grid_columnconfigure(1, weight=1)

        # Fonte
        ctk.CTkLabel(
            files_frame,
            text="Planilha FONTE (FRE):",
            font=ctk.CTkFont(size=13),
        ).grid(row=0, column=0, padx=12, pady=12, sticky="w")

        self.source_entry = ctk.CTkEntry(
            files_frame,
            placeholder_text="Selecione a planilha de origem...",
            state="disabled",
        )
        self.source_entry.grid(row=0, column=1, padx=8, pady=12, sticky="ew")

        ctk.CTkButton(
            files_frame,
            text="Escolher",
            width=100,
            command=self._select_source,
        ).grid(row=0, column=2, padx=12, pady=12)

        # Destino
        ctk.CTkLabel(
            files_frame,
            text="Planilha DESTINO (LAE):",
            font=ctk.CTkFont(size=13),
        ).grid(row=1, column=0, padx=12, pady=12, sticky="w")

        self.dest_entry = ctk.CTkEntry(
            files_frame,
            placeholder_text="Selecione a planilha de destino...",
            state="disabled",
        )
        self.dest_entry.grid(row=1, column=1, padx=8, pady=12, sticky="ew")

        ctk.CTkButton(
            files_frame,
            text="Escolher",
            width=100,
            command=self._select_dest,
        ).grid(row=1, column=2, padx=12, pady=12)

        # === Seção 2: Seleção de aba e botão detectar ===
        controls_frame = ctk.CTkFrame(self)
        controls_frame.grid(row=1, column=0, padx=16, pady=8, sticky="ew")

        ctk.CTkLabel(
            controls_frame,
            text="Aba de origem:",
            font=ctk.CTkFont(size=13),
        ).pack(side="left", padx=12, pady=12)

        self.sheet_combo = ctk.CTkComboBox(
            controls_frame,
            values=[""],
            width=200,
            state="disabled",
            command=self._on_sheet_selected,
        )
        self.sheet_combo.pack(side="left", padx=8, pady=12)

        self.detect_btn = ctk.CTkButton(
            controls_frame,
            text="Detectar Campos",
            width=140,
            command=self._detect_fields,
            state="disabled",
            fg_color="green",
            hover_color="darkgreen",
        )
        self.detect_btn.pack(side="left", padx=16, pady=12)

        # Status label
        self.status_label = ctk.CTkLabel(
            controls_frame,
            text="",
            text_color="gray",
        )
        self.status_label.pack(side="right", padx=12, pady=12)

        # === Seção 3: Tabela de resultados ===
        results_label = ctk.CTkLabel(
            self,
            text="Campos Detectados",
            font=ctk.CTkFont(size=15, weight="bold"),
            anchor="w",
        )
        results_label.grid(row=2, column=0, padx=20, pady=(12, 4), sticky="nw")

        self.results_frame = ScrollableResultsFrame(self, height=350)
        self.results_frame.grid(row=2, column=0, padx=16, pady=(0, 8), sticky="nsew")

        # Placeholder inicial
        placeholder = ctk.CTkLabel(
            self.results_frame,
            text="Selecione as planilhas e clique em 'Detectar Campos'",
            text_color="gray",
            font=ctk.CTkFont(size=14),
        )
        placeholder.grid(row=0, column=0, padx=20, pady=40)

        # === Seção 4: Botões de ação ===
        actions_frame = ctk.CTkFrame(self, fg_color="transparent")
        actions_frame.grid(row=3, column=0, padx=16, pady=16, sticky="ew")

        self.save_btn = ctk.CTkButton(
            actions_frame,
            text="Salvar na Planilha Destino",
            width=200,
            height=40,
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self._save_to_dest,
            state="disabled",
        )
        self.save_btn.pack(side="right", padx=8)

        ctk.CTkButton(
            actions_frame,
            text="Fechar",
            width=100,
            height=40,
            fg_color="gray",
            hover_color="darkgray",
            command=self.destroy,
        ).pack(side="right", padx=8)

        # Rodapé
        footer = ctk.CTkLabel(
            self,
            text="Dica: No campo 'Valor', você pode digitar uma referência de célula (ex: B7) para buscar o valor automaticamente.",
            text_color="gray",
            font=ctk.CTkFont(size=11),
        )
        footer.grid(row=4, column=0, padx=16, pady=(0, 12), sticky="w")

    def _select_source(self):
        """Abre diálogo para selecionar planilha fonte."""
        path_str = filedialog.askopenfilename(
            title="Selecione a planilha FONTE",
            filetypes=[
                ("Planilhas Excel", "*.xls *.xlsx *.xlsm"),
                ("Todos os arquivos", "*.*"),
            ],
        )
        if not path_str:
            return

        try:
            path = Path(path_str)
            reader = WorkbookReader(path)
        except SystemExit as e:
            messagebox.showerror("Erro", str(e))
            return
        except Exception as e:
            messagebox.showerror("Erro ao abrir planilha", str(e))
            return

        self.source_path = path
        self.reader = reader

        # Atualiza entry
        self.source_entry.configure(state="normal")
        self.source_entry.delete(0, "end")
        self.source_entry.insert(0, path.name)
        self.source_entry.configure(state="disabled")

        # Atualiza combobox de abas
        self.sheet_combo.configure(state="normal", values=reader.sheet_names)
        if "FRE" in reader.sheet_names:
            self.sheet_combo.set("FRE")
            self.sheet_name = "FRE"
        elif reader.sheet_names:
            self.sheet_combo.set(reader.sheet_names[0])
            self.sheet_name = reader.sheet_names[0]

        self._update_detect_button()
        self._set_status(f"Fonte carregada: {len(reader.sheet_names)} aba(s)")

    def _select_dest(self):
        """Abre diálogo para selecionar planilha destino."""
        path_str = filedialog.askopenfilename(
            title="Selecione a planilha DESTINO",
            filetypes=[
                ("Planilhas Excel", "*.xlsm *.xlsx *.xls"),
                ("Todos os arquivos", "*.*"),
            ],
        )
        if not path_str:
            return

        self.dest_path = Path(path_str)

        self.dest_entry.configure(state="normal")
        self.dest_entry.delete(0, "end")
        self.dest_entry.insert(0, self.dest_path.name)
        self.dest_entry.configure(state="disabled")

        self._set_status("Destino selecionado")

    def _on_sheet_selected(self, choice: str):
        """Callback quando uma aba é selecionada."""
        self.sheet_name = choice
        self._update_detect_button()

    def _update_detect_button(self):
        """Habilita/desabilita o botão de detectar."""
        if self.reader and self.sheet_name:
            self.detect_btn.configure(state="normal")
        else:
            self.detect_btn.configure(state="disabled")

    def _detect_fields(self):
        """Detecta os campos da planilha fonte."""
        if not self.reader or not self.sheet_name:
            messagebox.showwarning("Atenção", "Selecione a planilha e a aba de origem.")
            return

        try:
            self.sheet = self.reader.load_sheet(self.sheet_name)
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao carregar a aba: {e}")
            return

        # Processa mapeamentos
        mappings = build_mappings()
        results: List[MappingResult] = []

        for mapping in mappings:
            value, origin_cell, status = resolve_mapping(self.sheet, mapping)
            if value is None and mapping.default_sources:
                default_value, default_origin, default_status = fetch_from_default_sources(
                    self.sheet, mapping
                )
                if default_value is not None:
                    value, origin_cell, status = default_value, default_origin, default_status
            results.append(
                MappingResult(
                    mapping=mapping,
                    value=value,
                    source_cell=origin_cell,
                    status=status,
                )
            )

        # Atualiza a tabela
        self.results_frame.populate(results)
        self.save_btn.configure(state="normal")

        # Conta resultados
        found = sum(1 for r in results if r.value)
        self._set_status(f"Detectados {found}/{len(results)} campos com valor")

    def _save_to_dest(self):
        """Salva os valores na planilha destino."""
        if not self.dest_path:
            messagebox.showwarning("Atenção", "Selecione a planilha DESTINO.")
            return

        if not self.sheet:
            messagebox.showwarning("Atenção", "Clique em 'Detectar Campos' primeiro.")
            return

        # Obtém resultados atualizados
        updated_results = self.results_frame.get_updated_results(self.sheet)

        # Verifica se há algo para salvar
        if not any(r.value for r in updated_results):
            if not messagebox.askyesno(
                "Confirmar",
                "Nenhum campo tem valor definido. Deseja continuar mesmo assim?",
            ):
                return

        # Cria backup
        try:
            backup_path = create_backup(self.dest_path)
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao criar backup: {e}")
            return

        # Salva
        try:
            save_to_destination(self.dest_path, updated_results)
        except SystemExit as e:
            messagebox.showerror("Erro", str(e))
            return
        except Exception as e:
            messagebox.showerror("Erro ao salvar", str(e))
            return

        messagebox.showinfo(
            "Sucesso",
            f"Planilha atualizada com sucesso!\n\nBackup salvo como:\n{backup_path.name}",
        )
        self._set_status("Salvo com sucesso!")

    def _set_status(self, text: str):
        """Atualiza o label de status."""
        self.status_label.configure(text=text)


def main():
    """Ponto de entrada principal."""
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
