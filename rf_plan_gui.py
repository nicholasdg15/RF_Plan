#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
rf_plan_gui.py
==============
Interface gráfica moderna para o atualizar_rf_plan.py.

NÃO altera nenhuma função do arquivo original. Apenas envolve as funções
existentes em uma GUI baseada em CustomTkinter, redirecionando input() e
print() para a janela.

Recursos:
- 5 categorias na sidebar (Importar, Exportar, Gerar, Vizinhanças, Gerenciar)
- Drag & drop de arquivos .xlsx (tkinterdnd2)
- Toolbar de ações rápidas (abrir destino / criar backup / abrir pasta / atualizar)
- Painel com status do RF_Plan_CGI.xlsx (existe, tamanho, modificado, backup)
- Barra de progresso durante operações
- Log colorido (sucesso/aviso/erro) + log persistente em rf_plan_gui.log
- Atalhos de teclado: Ctrl+1..5 (categoria), Ctrl+B (backup), F5, Ctrl+Q
- Lembra últimas pastas usadas (~/.rf_plan_config.json)
- Pré-visualização de Excel ao soltar drag & drop
- Tema escuro/claro

Requisitos: pandas, openpyxl, customtkinter, tkinterdnd2
"""

from __future__ import annotations

import builtins
import io
import json
import logging
import os
import queue
import subprocess
import sys
import threading
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any, List, Optional

# --- GUI deps ---------------------------------------------------------------
try:
    import customtkinter as ctk
except ImportError:
    print("ERRO: instale customtkinter -> pip install customtkinter")
    raise

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except ImportError:
    HAS_DND = False

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# --- Backend (NÃO mexer no original) ----------------------------------------
THIS_DIR = Path(__file__).resolve().parent
if str(THIS_DIR) not in sys.path:
    sys.path.insert(0, str(THIS_DIR))

import atualizar_rf_plan as backend  # noqa: E402

try:
    from openpyxl import load_workbook  # noqa: E402
except ImportError:
    load_workbook = None  # type: ignore


# ---------------------------------------------------------------------------
# Configuração persistente
# ---------------------------------------------------------------------------
CONFIG_PATH = Path.home() / ".rf_plan_config.json"
DEFAULT_CONFIG = {
    "ultima_pasta_origem": "",
    "ultima_pasta_destino": "",
    "tema": "dark",
    "ultimas_estacoes": [],
}


def carregar_config() -> dict:
    if CONFIG_PATH.exists():
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
            return {**DEFAULT_CONFIG, **data}
        except Exception:
            return dict(DEFAULT_CONFIG)
    return dict(DEFAULT_CONFIG)


def salvar_config(cfg: dict) -> None:
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


CONFIG = carregar_config()


# ---------------------------------------------------------------------------
# Logging persistente em arquivo (auditoria)
# ---------------------------------------------------------------------------
LOG_FILE = THIS_DIR / "rf_plan_gui.log"
logger = logging.getLogger("rf_plan_gui")
logger.setLevel(logging.INFO)
if not logger.handlers:
    try:
        fh = logging.FileHandler(LOG_FILE, encoding="utf-8")
        fh.setFormatter(logging.Formatter(
            "%(asctime)s | %(levelname)-7s | %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S"))
        logger.addHandler(fh)
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def _formatar_tamanho(bytes_: float) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if bytes_ < 1024:
            return f"{bytes_:.1f} {unit}"
        bytes_ /= 1024
    return f"{bytes_:.1f} TB"


def _info_arquivo(path: str) -> dict:
    if not os.path.exists(path):
        return {"existe": False, "tamanho": "-", "modificado": "-"}
    try:
        st = os.stat(path)
        return {
            "existe": True,
            "tamanho": _formatar_tamanho(float(st.st_size)),
            "modificado": datetime.fromtimestamp(st.st_mtime).strftime("%d/%m/%Y %H:%M"),
        }
    except Exception:
        return {"existe": True, "tamanho": "?", "modificado": "?"}


def _abrir_no_explorer(path: str):
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception as e:
        messagebox.showerror("Erro", f"Não foi possível abrir:\n{path}\n\n{e}")


# ---------------------------------------------------------------------------
# Janela base — workaround p/ usar CustomTkinter + TkinterDnD
# ---------------------------------------------------------------------------
if HAS_DND:
    class CTkDnD(ctk.CTk, TkinterDnD.DnDWrapper):
        def __init__(self, *args, **kwargs):
            super().__init__(*args, **kwargs)
            try:
                self.TkdndVersion = TkinterDnD._require(self)
            except Exception:
                pass
else:
    class CTkDnD(ctk.CTk):  # type: ignore
        pass


# ---------------------------------------------------------------------------
# Diálogos
# ---------------------------------------------------------------------------
class DialogoEntradaTexto(ctk.CTkToplevel):
    def __init__(self, parent, titulo: str, prompt: str,
                 placeholder: str = "", multilinha: bool = False,
                 sugestoes: Optional[List[str]] = None):
        super().__init__(parent)
        self.title(titulo)
        self.geometry("520x260" if multilinha else "520x200")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.resultado: Optional[str] = None

        self.update_idletasks()
        x = parent.winfo_x() + (parent.winfo_width() // 2) - 260
        y = parent.winfo_y() + (parent.winfo_height() // 2) - 100
        self.geometry(f"+{max(x, 0)}+{max(y, 0)}")

        ctk.CTkLabel(self, text=prompt, wraplength=480,
                     font=ctk.CTkFont(size=13)).pack(padx=20, pady=(20, 10))

        if multilinha:
            self.entrada = ctk.CTkTextbox(self, height=80, width=480)
            self.entrada.pack(padx=20, pady=(0, 10))
            self.entrada.focus_set()
        else:
            self.entrada = ctk.CTkEntry(self, width=480, placeholder_text=placeholder)
            self.entrada.pack(padx=20, pady=(0, 10))
            self.entrada.focus_set()
            self.entrada.bind("<Return>", lambda e: self._ok())

        if sugestoes:
            sug_frame = ctk.CTkFrame(self, fg_color="transparent")
            sug_frame.pack(padx=20, pady=(0, 5), fill="x")
            ctk.CTkLabel(sug_frame, text="Recentes:",
                         font=ctk.CTkFont(size=11)).pack(side="left", padx=(0, 6))
            for s in sugestoes[:5]:
                btn = ctk.CTkButton(sug_frame, text=s, width=70, height=22,
                                    font=ctk.CTkFont(size=11),
                                    command=lambda v=s: self._aplicar_sugestao(v))
                btn.pack(side="left", padx=2)

        botoes = ctk.CTkFrame(self, fg_color="transparent")
        botoes.pack(pady=10)
        ctk.CTkButton(botoes, text="OK", width=100,
                      command=self._ok).pack(side="left", padx=6)
        ctk.CTkButton(botoes, text="Cancelar", width=100,
                      fg_color="gray40", hover_color="gray30",
                      command=self._cancelar).pack(side="left", padx=6)

        self.protocol("WM_DELETE_WINDOW", self._cancelar)
        self.wait_window()

    def _aplicar_sugestao(self, valor: str):
        if isinstance(self.entrada, ctk.CTkEntry):
            self.entrada.delete(0, "end")
            self.entrada.insert(0, valor)
        else:
            self.entrada.delete("1.0", "end")
            self.entrada.insert("1.0", valor)

    def _ok(self):
        if isinstance(self.entrada, ctk.CTkEntry):
            self.resultado = self.entrada.get().strip()
        else:
            self.resultado = self.entrada.get("1.0", "end").strip()
        self.destroy()

    def _cancelar(self):
        self.resultado = ""
        self.destroy()


class DialogoPreVisualizacao(ctk.CTkToplevel):
    def __init__(self, parent, caminho: str):
        super().__init__(parent)
        self.title("Pré-visualização do arquivo")
        self.geometry("560x400")
        self.transient(parent)
        self.grab_set()
        self.confirmado = False

        nome = os.path.basename(caminho)
        ctk.CTkLabel(self, text=f"Arquivo: {nome}",
                     font=ctk.CTkFont(size=14, weight="bold"),
                     wraplength=520).pack(padx=20, pady=(20, 5))
        ctk.CTkLabel(self, text=caminho, text_color="gray60",
                     wraplength=520, font=ctk.CTkFont(size=11)
                     ).pack(padx=20, pady=(0, 10))

        info_frame = ctk.CTkFrame(self)
        info_frame.pack(padx=20, pady=10, fill="both", expand=True)

        cols = ("aba", "linhas", "colunas")
        tree = ttk.Treeview(info_frame, columns=cols, show="headings", height=10)
        tree.heading("aba", text="Aba")
        tree.heading("linhas", text="Linhas")
        tree.heading("colunas", text="Colunas")
        tree.column("aba", width=240)
        tree.column("linhas", width=100, anchor="center")
        tree.column("colunas", width=100, anchor="center")
        tree.pack(side="left", fill="both", expand=True, padx=10, pady=10)

        scroll = ttk.Scrollbar(info_frame, orient="vertical", command=tree.yview)
        scroll.pack(side="right", fill="y")
        tree.configure(yscrollcommand=scroll.set)

        try:
            if load_workbook is None:
                raise RuntimeError("openpyxl não disponível")
            wb = load_workbook(caminho, read_only=True)
            for nome_aba in wb.sheetnames:
                ws = wb[nome_aba]
                tree.insert("", "end", values=(nome_aba,
                                               ws.max_row or 0,
                                               ws.max_column or 0))
            wb.close()
        except Exception as e:
            tree.insert("", "end", values=(f"Erro: {e}", "-", "-"))

        botoes = ctk.CTkFrame(self, fg_color="transparent")
        botoes.pack(pady=15)
        ctk.CTkButton(botoes, text="Confirmar e importar", width=180,
                      command=self._confirmar).pack(side="left", padx=8)
        ctk.CTkButton(botoes, text="Cancelar", width=120,
                      fg_color="gray40", hover_color="gray30",
                      command=self.destroy).pack(side="left", padx=8)

        self.wait_window()

    def _confirmar(self):
        self.confirmado = True
        self.destroy()


class DialogoSelecionarElemento(ctk.CTkToplevel):
    """Mostra os valores únicos de uma coluna como uma lista pesquisável.

    O usuário digita no campo de busca e a lista filtra em tempo real.
    Clicar em um item retorna o nome.
    """

    def __init__(self, parent, prompt: str, elementos: List[str]):
        super().__init__(parent)
        self.title("Selecionar elemento")
        self.geometry("560x520")
        self.transient(parent)
        self.grab_set()
        self.resultado: Optional[str] = None
        self._todos = sorted({e for e in elementos if e and str(e).strip()})

        self.update_idletasks()
        try:
            x = parent.winfo_x() + (parent.winfo_width() // 2) - 280
            y = parent.winfo_y() + (parent.winfo_height() // 2) - 260
            self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        except Exception:
            pass

        ctk.CTkLabel(self, text="Escolha o elemento (source.ne_name)",
                     font=ctk.CTkFont(size=15, weight="bold")
                     ).pack(pady=(18, 4))
        ctk.CTkLabel(self, text=prompt, wraplength=500,
                     text_color="gray60",
                     font=ctk.CTkFont(size=11)).pack(pady=(0, 10))

        # Campo de busca
        self.var_busca = tk.StringVar()
        self.var_busca.trace_add("write", lambda *_: self._refiltrar())
        self.entry_busca = ctk.CTkEntry(
            self, textvariable=self.var_busca, width=500,
            placeholder_text="🔍 digite para filtrar...",
            font=ctk.CTkFont(size=13),
        )
        self.entry_busca.pack(padx=20, pady=(0, 6))
        self.entry_busca.focus_set()
        self.entry_busca.bind("<Return>", self._enter_busca)
        self.entry_busca.bind("<Escape>", lambda e: self._cancelar())

        self.lbl_contador = ctk.CTkLabel(
            self, text="", font=ctk.CTkFont(size=11),
            text_color="gray60",
        )
        self.lbl_contador.pack(pady=(0, 6))

        # Lista (scrollable frame com botões)
        self.frame_lista = ctk.CTkScrollableFrame(self, width=500, height=300)
        self.frame_lista.pack(padx=20, pady=4, fill="both", expand=True)

        # Rodapé com OK manual e cancelar
        rodape = ctk.CTkFrame(self, fg_color="transparent")
        rodape.pack(pady=10)
        ctk.CTkButton(rodape, text="Usar texto digitado", width=160,
                      command=self._usar_texto).pack(side="left", padx=6)
        ctk.CTkButton(rodape, text="Cancelar", width=120,
                      fg_color="gray40", hover_color="gray30",
                      command=self._cancelar).pack(side="left", padx=6)

        self.protocol("WM_DELETE_WINDOW", self._cancelar)
        self._refiltrar()
        self.wait_window()

    def _refiltrar(self):
        termo = self.var_busca.get().strip().lower()
        for w in self.frame_lista.winfo_children():
            w.destroy()

        if termo:
            filtrados = [e for e in self._todos if termo in e.lower()]
        else:
            filtrados = self._todos

        # Limita a 200 para não travar a UI
        limite = 200
        mostrados = filtrados[:limite]

        for el in mostrados:
            ctk.CTkButton(
                self.frame_lista, text=el, anchor="w",
                height=32, corner_radius=6,
                font=ctk.CTkFont(size=12),
                command=lambda v=el: self._escolher(v),
            ).pack(fill="x", pady=2, padx=4)

        total = len(filtrados)
        if total > limite:
            self.lbl_contador.configure(
                text=f"Mostrando {limite} de {total} resultados — refine a busca")
        else:
            self.lbl_contador.configure(
                text=f"{total} elemento(s) {'encontrado(s)' if termo else 'no total'}")

    def _enter_busca(self, _ev=None):
        # Se filtrou para apenas 1, seleciona; senão usa o texto digitado
        termo = self.var_busca.get().strip()
        if not termo:
            return
        filtrados = [e for e in self._todos if termo.lower() in e.lower()]
        if len(filtrados) == 1:
            self._escolher(filtrados[0])
        elif termo in self._todos:
            self._escolher(termo)
        else:
            self._usar_texto()

    def _escolher(self, valor: str):
        self.resultado = valor
        self.destroy()

    def _usar_texto(self):
        valor = self.var_busca.get().strip()
        if valor:
            self.resultado = valor
        self.destroy()

    def _cancelar(self):
        self.resultado = ""
        self.destroy()


class DialogoSelecionarMultiElementos(ctk.CTkToplevel):
    """Lista pesquisável + multi-seleção com chips na ordem de inclusão."""

    def __init__(self, parent, prompt: str, elementos: List[str]):
        super().__init__(parent)
        self.title("Selecionar múltiplos elementos")
        self.geometry("640x600")
        self.minsize(540, 440)
        self.resizable(True, True)
        self.transient(parent)
        self.grab_set()
        self.resultado: List[str] = []
        self._todos = sorted({e for e in elementos if e and str(e).strip()})
        self._selecionados: List[str] = []

        self.update_idletasks()
        try:
            x = parent.winfo_x() + (parent.winfo_width() // 2) - 320
            y = parent.winfo_y() + (parent.winfo_height() // 2) - 300
            self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        except Exception:
            pass

        # ----- RODAPÉ ancorado ao fundo (PRIMEIRO p/ sempre ficar visível) -----
        rodape = ctk.CTkFrame(self, fg_color="transparent")
        rodape.pack(side="bottom", fill="x", padx=12, pady=10)
        ctk.CTkButton(rodape, text="✓ Confirmar", height=36,
                      font=ctk.CTkFont(size=13, weight="bold"),
                      command=self._confirmar).pack(side="left", padx=4, expand=True, fill="x")
        ctk.CTkButton(rodape, text="Limpar", height=36, width=100,
                      fg_color="gray40", hover_color="gray30",
                      command=self._limpar_selecao).pack(side="left", padx=4)
        ctk.CTkButton(rodape, text="Cancelar", height=36, width=110,
                      fg_color="gray40", hover_color="gray30",
                      command=self._cancelar).pack(side="left", padx=4)

        # ----- Chips (selecionados) — também ancorado ao fundo -----
        ctk.CTkLabel(self, text="Selecionados (na ordem):",
                     font=ctk.CTkFont(size=11, weight="bold"),
                     anchor="w").pack(side="bottom", padx=22, pady=(0, 1), fill="x")
        self.frame_chips = ctk.CTkScrollableFrame(self, height=55,
                                                  orientation="horizontal")
        self.frame_chips.pack(side="bottom", padx=20, pady=(0, 2), fill="x")

        # ----- Topo: título + prompt + busca -----
        ctk.CTkLabel(self, text="Selecione os elementos (ordem importa)",
                     font=ctk.CTkFont(size=15, weight="bold")
                     ).pack(pady=(14, 4))
        ctk.CTkLabel(self, text=prompt, wraplength=580,
                     text_color="gray60",
                     font=ctk.CTkFont(size=11)).pack(pady=(0, 8))

        self.var_busca = tk.StringVar()
        self.var_busca.trace_add("write", lambda *_: self._refiltrar())
        self.entry_busca = ctk.CTkEntry(
            self, textvariable=self.var_busca,
            placeholder_text="🔍 digite para filtrar...",
            font=ctk.CTkFont(size=13),
        )
        self.entry_busca.pack(padx=20, pady=(0, 4), fill="x")
        self.entry_busca.focus_set()
        self.entry_busca.bind("<Escape>", lambda e: self._cancelar())

        self.lbl_contador = ctk.CTkLabel(
            self, text="", font=ctk.CTkFont(size=11), text_color="gray60",
        )
        self.lbl_contador.pack(pady=(0, 2))

        ctk.CTkLabel(self, text="Disponíveis (clique para adicionar):",
                     font=ctk.CTkFont(size=12, weight="bold"),
                     anchor="w").pack(padx=22, pady=(4, 2), fill="x")
        # Frame da lista — pega o espaço sobrando entre topo e rodapé
        self.frame_lista = ctk.CTkScrollableFrame(self)
        self.frame_lista.pack(padx=20, pady=(0, 8), fill="both", expand=True)

        self.protocol("WM_DELETE_WINDOW", self._cancelar)
        self._refiltrar()
        self._atualizar_chips()
        self.wait_window()

    def _refiltrar(self):
        termo = self.var_busca.get().strip().lower()
        for w in self.frame_lista.winfo_children():
            w.destroy()
        if termo:
            filtrados = [e for e in self._todos if termo in e.lower()]
        else:
            filtrados = self._todos
        limite = 200
        for el in filtrados[:limite]:
            ja = el in self._selecionados
            ctk.CTkButton(
                self.frame_lista,
                text=("✓  " if ja else "+  ") + el,
                anchor="w", height=30, corner_radius=6,
                fg_color=("gray70", "gray30") if ja else None,
                font=ctk.CTkFont(size=12),
                command=lambda v=el: self._adicionar(v),
            ).pack(fill="x", pady=2, padx=4)
        total = len(filtrados)
        if total > limite:
            self.lbl_contador.configure(
                text=f"Mostrando {limite} de {total} — refine a busca")
        else:
            self.lbl_contador.configure(text=f"{total} disponível(eis)")

    def _atualizar_chips(self):
        for w in self.frame_chips.winfo_children():
            w.destroy()
        if not self._selecionados:
            ctk.CTkLabel(self.frame_chips, text="(nenhum selecionado)",
                         text_color="gray60",
                         font=ctk.CTkFont(size=11)).pack(pady=10)
            return
        # Cada chip: índice + nome + botão X
        for i, el in enumerate(self._selecionados, start=1):
            chip = ctk.CTkFrame(self.frame_chips, corner_radius=12,
                                fg_color=("#3b82f6", "#1d4ed8"))
            chip.pack(side="left", padx=4, pady=4)
            ctk.CTkLabel(chip, text=f"{i}. {el}",
                         font=ctk.CTkFont(size=11),
                         text_color="white").pack(side="left", padx=(10, 4), pady=4)
            ctk.CTkButton(chip, text="✕", width=22, height=22,
                          fg_color="transparent", text_color="white",
                          hover_color=("#1d4ed8", "#1e40af"),
                          font=ctk.CTkFont(size=11, weight="bold"),
                          command=lambda v=el: self._remover(v)
                          ).pack(side="left", padx=(0, 4))

    def _adicionar(self, valor: str):
        if valor not in self._selecionados:
            self._selecionados.append(valor)
        self._atualizar_chips()
        self._refiltrar()

    def _remover(self, valor: str):
        if valor in self._selecionados:
            self._selecionados.remove(valor)
        self._atualizar_chips()
        self._refiltrar()

    def _limpar_selecao(self):
        self._selecionados.clear()
        self._atualizar_chips()
        self._refiltrar()

    def _confirmar(self):
        self.resultado = list(self._selecionados)
        self.destroy()

    def _cancelar(self):
        self.resultado = []
        self.destroy()


class DialogoSelecionarAba(ctk.CTkToplevel):
    """Mostra lista de abas como botões clicáveis. Retorna o ÍNDICE 1-based
    em string (compatível com o backend que faz int(input(...))).
    """

    def __init__(self, parent, prompt: str, sheets: List[str]):
        super().__init__(parent)
        self.title("Selecionar aba")
        self.geometry("520x420")
        self.transient(parent)
        self.grab_set()
        self.resultado_indice: Optional[str] = None

        self.update_idletasks()
        try:
            x = parent.winfo_x() + (parent.winfo_width() // 2) - 260
            y = parent.winfo_y() + (parent.winfo_height() // 2) - 210
            self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        except Exception:
            pass

        ctk.CTkLabel(self, text="Escolha a aba a importar",
                     font=ctk.CTkFont(size=15, weight="bold")
                     ).pack(pady=(18, 4))
        ctk.CTkLabel(self, text=prompt, wraplength=460,
                     text_color="gray60",
                     font=ctk.CTkFont(size=11)).pack(pady=(0, 12))

        frame = ctk.CTkScrollableFrame(self, width=460, height=270)
        frame.pack(padx=20, pady=4, fill="both", expand=True)

        for i, sheet in enumerate(sheets, start=1):
            ctk.CTkButton(
                frame, text=f"{i}.   {sheet}", anchor="w",
                height=38, corner_radius=8,
                font=ctk.CTkFont(size=13),
                command=lambda idx=i: self._escolher(idx),
            ).pack(fill="x", pady=3, padx=4)

        ctk.CTkButton(self, text="Cancelar", width=120,
                      fg_color="gray40", hover_color="gray30",
                      command=self.destroy).pack(pady=(8, 16))

        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.wait_window()

    def _escolher(self, idx: int):
        self.resultado_indice = str(idx)
        self.destroy()


# ---------------------------------------------------------------------------
# Redirecionamento de stdout/stderr
# ---------------------------------------------------------------------------
class StdoutRedirector(io.TextIOBase):
    """Redireciona stdout/stderr para a fila da GUI.

    Tolerante a stream_orig None (caso do pythonw, onde não há console).
    """

    def __init__(self, fila: queue.Queue, stream_orig):
        self.fila = fila
        self.stream_orig = stream_orig

    def write(self, s):
        if s:
            self.fila.put(("log", s))
            if self.stream_orig is not None:
                try:
                    self.stream_orig.write(s)
                except Exception:
                    pass
        return len(s) if s else 0

    def flush(self):
        if self.stream_orig is not None:
            try:
                self.stream_orig.flush()
            except Exception:
                pass


# ---------------------------------------------------------------------------
# Wrapper local: importa as bases 5G SEM auto-gerar 5G_4G_NEW / 5G_5G_NEW
# ---------------------------------------------------------------------------
def importar_vizinhas_5g_so_base():
    """Importa as abas Resultado_Vizinhas_5G_4G e 5G_5G no arquivo destino
    e PARA por aí — não chama preencher_5g_4g_new() / preencher_5g_5g_new()
    automaticamente como o backend original faz.

    Use depois 'Gerar Vizinhas 5G_4G' e 'Gerar Vizinhas 5G_5G' separadamente.
    """
    import pandas as pd
    from openpyxl import load_workbook

    print("\n=== IMPORTAR EXPORT VIZINHAS 5G (somente base) ===")

    origem = backend.escolher_arquivo_entrada(
        "Selecione o arquivo de export de vizinhas 5G"
    )
    if not origem:
        print("⚠️ Arquivo não selecionado.")
        return

    try:
        xls = pd.ExcelFile(origem)
    except Exception as e:
        print(f"❌ Erro ao abrir arquivo: {e}")
        return

    if len(xls.sheet_names) < 3:
        print("❌ O arquivo deve conter ao menos 3 abas.")
        return

    mapeamento = {
        1: "Resultado_Vizinhas_5G_4G",
        2: "Resultado_Vizinhas_5G_5G",
    }

    try:
        wb = load_workbook(backend.ARQUIVO_DESTINO)
    except Exception as e:
        print(f"❌ Erro ao abrir arquivo destino: {e}")
        return

    for idx, aba_destino in mapeamento.items():
        try:
            df = pd.read_excel(origem, sheet_name=idx, dtype=str).fillna("")
        except Exception as e:
            print(f"⚠️ Erro ao ler aba {idx}: {e}")
            continue

        if aba_destino not in wb.sheetnames:
            print(f"❌ Aba {aba_destino} não existe no destino.")
            continue

        ws = wb[aba_destino]
        backend._limpar_aba_preservar_header(ws)

        # ⚠ IMPORTANTE: mapear coluna por NOME (não por posição!).
        # A ordem do arquivo exportado mudou (ex: target.x2ip antes era pos 30,
        # agora é pos 38), enquanto a aba destino mantém o cabeçalho antigo.
        # Append posicional bagunçaria valores (IP virando subcarrierspacing).
        headers_dest = [str(c.value).strip() if c.value is not None else ""
                        for c in ws[1]]
        # mapa lowercase → nome real no destino
        dest_lower = {h.lower(): h for h in headers_dest if h}
        # mapa origem (lowercase) → coluna real do df
        src_lower = {str(c).strip().lower(): c for c in df.columns}

        # Faltantes p/ aviso
        faltam_no_destino = [c for c in df.columns
                             if str(c).strip().lower() not in dest_lower]
        if faltam_no_destino:
            print(f"  ℹ️ {aba_destino}: colunas do arquivo ignoradas (não existem "
                  f"no destino): {faltam_no_destino[:5]}"
                  f"{'…' if len(faltam_no_destino) > 5 else ''}")

        for _, r in df.iterrows():
            nova_linha = [""] * len(headers_dest)
            for j, dest_col in enumerate(headers_dest):
                if not dest_col:
                    continue
                src_col = src_lower.get(dest_col.lower())
                if src_col is None:
                    continue
                v = r.get(src_col, "")
                nova_linha[j] = "" if v is None else str(v)
            ws.append(nova_linha)

        print(f"✅ {aba_destino} importada ({len(df)} linhas, "
              f"mapeadas por nome de coluna).")

    try:
        wb.save(backend.ARQUIVO_DESTINO)
        print("\n💾 Bases 5G salvas no arquivo destino.")
        print("👉 Agora use 'Gerar Vizinhas 5G_4G' e 'Gerar Vizinhas 5G_5G' "
              "para processar por nome do elemento.")
    except Exception as e:
        print(f"❌ Erro ao salvar: {e}")


# ---------------------------------------------------------------------------
# Wrappers locais: geração de vizinhanças para MÚLTIPLOS elementos
# ---------------------------------------------------------------------------
# Cada função pede a lista de elementos (separados por vírgula).
# Quando rodando dentro da GUI, o input() é interceptado e abre o diálogo
# de multi-seleção (DialogoSelecionarMultiElementos). Em CLI funciona com
# texto separado por vírgula.
#
# A aba destino é limpa UMA vez e os elementos são processados na ordem
# em que foram informados, mantendo a mesma transformação da versão
# single-element do backend.

def _gerar_vizinhas_generico(
    aba_origem: str,
    aba_destino: str,
    montar_linha,
    label: str,
):
    """Núcleo da geração multi-elemento.

    montar_linha(headers, r) -> list (linha pronta para append) ou None p/ pular
    """
    import pandas as pd
    from openpyxl import load_workbook

    print(f"\n=== {label} (MÚLTIPLOS ELEMENTOS) ===")

    raw = input(
        "👉 Digite os elementos (source.ne_name) separados por vírgula: "
    ).strip()
    if not raw:
        print("⚠️ Nenhum elemento informado.")
        return
    elementos = [e.strip() for e in raw.split(",") if e.strip()]
    if not elementos:
        print("⚠️ Nenhum elemento válido.")
        return

    df_all = backend._ler_sheet_df_safe(backend.ARQUIVO_DESTINO, aba_origem)
    if df_all.empty:
        print(f"⚠️ Aba {aba_origem} vazia ou não encontrada.")
        return
    if "source.ne_name" not in df_all.columns:
        print(f"⚠️ Coluna 'source.ne_name' não encontrada em {aba_origem}.")
        return

    try:
        wb = load_workbook(backend.ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro ao abrir destino: {e}")
        return
    if aba_destino not in wb.sheetnames:
        print(f"⚠️ Aba {aba_destino} não existe no destino.")
        return

    ws = wb[aba_destino]
    backend._limpar_aba_preservar_header(ws)
    headers = [c.value for c in ws[1]]

    total = 0
    for elemento in elementos:
        df = df_all[df_all["source.ne_name"].astype(str) == elemento].copy()
        if df.empty:
            print(f"  · {elemento}: 0 relações (pulando)")
            continue
        n = 0
        for _, r in df.iterrows():
            linha = montar_linha(headers, r)
            if linha is None:
                continue
            ws.append(linha)
            n += 1
            total += 1
        print(f"  · {elemento}: {n} relações")

    try:
        wb.save(backend.ARQUIVO_DESTINO)
        print(f"\n✅ {aba_destino}: {total} registros para {len(elementos)} elemento(s).")
    except Exception as e:
        print(f"⚠️ Erro ao salvar: {e}")


def _idx_safe(headers, col):
    try:
        return headers.index(col)
    except ValueError:
        return None


def gerar_vizinhas_multi_4g_4g_por_relacoes():
    """Gera 4G_4G_NEW filtrando o Resultado_Vizinhas_4G_4G por elemento(s).
    Diferente do 'gerar_vizinhas_multi_4g_4g' (que combina células de
    elementos da mesma estação) — este aqui usa relações já existentes
    na base importada (LTE-LTE da Ericsson).
    """
    def montar(headers, r):
        source_ne = str(r.get("source.ne_name", ""))
        target_ne = str(r.get("target.ne_name", ""))
        # remove 'E' inicial do target_enodeBName (mesma lógica do combinatório)
        target_enb = target_ne[1:] if (len(target_ne) > 1
                                       and target_ne[0].upper() == "E"
                                       and target_ne[1].isalnum()) else target_ne
        cosited = "1" if source_ne[3:] == target_ne[3:] else ""
        linha = [""] * len(headers)
        sets = {
            "source_cellName":                  r.get("source.cell_name", ""),
            "target_cellName":                  r.get("target.cell_name", ""),
            "target_enodeBName":                target_enb,
            "target_enodeBId":                  r.get("target.enodebid", ""),
            "target_cellId":                    r.get("target.cellid", ""),
            "target_mcc":                       r.get("target.mcc", "") or "724",
            "target_mnc":                       r.get("target.mnc", "") or "5",
            "target_tac":                       r.get("target.tac", ""),
            "target_earfcnDl":                  r.get("target.cell_frequency", ""),
            "target_physicalLayerCellIdGroup":  r.get("target.physicalLayerCellIdGroup", ""),
            "target_physicalLayerSubCellId":    r.get("target.physicalLayerSubCellId", ""),
            "cositedCell":                      cosited,
        }
        for k, v in sets.items():
            i = _idx_safe(headers, k)
            if i is not None:
                linha[i] = v
        return linha
    _gerar_vizinhas_generico(
        aba_origem="Resultado_Vizinhas_4G_4G",
        aba_destino="4G_4G_NEW",
        montar_linha=montar,
        label="GERAR 4G_4G_NEW (por relações importadas)",
    )


def gerar_vizinhas_multi_4g_5g():
    def montar(headers, r):
        source_ne = str(r.get("source.ne_name", ""))
        target_ne = str(r.get("target.ne_name", ""))
        cosited = "1" if source_ne[3:] == target_ne[3:] else ""
        x2ip = str(r.get("target.x2ip", ""))
        x2ip = x2ip.split("/")[0] if x2ip else ""
        linha = [""] * len(headers)
        sets = {
            "source_cellName": r.get("source.cell_name", ""),
            "target_cellName": r.get("target.cell_name", ""),
            "target_gnodeBName": target_ne,
            "target_gnodeBId": r.get("target.gnodebid", ""),
            "target_gNBIdLength": "27",
            "target_localCellId": r.get("target.cellid", ""),
            "target_mcc": "724",
            "target_mnc": "5",
            "target_nRTAC": r.get("target.nrtac", ""),
            "target_arfcnValueGUtranDl": r.get("target.ssb", ""),
            "target_physicalLayerCellIdGroup": r.get("target.physicalLayerCellIdGroup", ""),
            "target_physicalLayerSubCellId": r.get("target.physicalLayerSubCellId", ""),
            "target_x2Ip": x2ip,
            "cositedCell": cosited,
        }
        for k, v in sets.items():
            i = _idx_safe(headers, k)
            if i is not None:
                linha[i] = v
        return linha
    _gerar_vizinhas_generico(
        aba_origem="Resultado_Vizinhas_4G_5G",
        aba_destino="4G_5G_NEW",
        montar_linha=montar,
        label="GERAR 4G_5G_NEW",
    )


def gerar_vizinhas_multi_5g_4g():
    def montar(headers, r):
        source_ne = str(r.get("source.ne_name", ""))
        target_ne = str(r.get("target.ne_name", ""))
        cosited = "1" if source_ne[3:] == target_ne[3:] else ""
        linha = [""] * len(headers)
        sets = {
            "source_cellName": r.get("source.cell_name", ""),
            "target_cellName": r.get("target.cell_name", ""),
            "target_enodeBName": target_ne,
            "target_enodeBId": r.get("target.enodebid", ""),
            "target_cellId": r.get("target.cellid", ""),
            "target_mcc": "724",
            "target_mnc": "5",
            "target_tac": r.get("target.tac", ""),
            "target_earfcnDl": r.get("target.cell_frequency", ""),
            "target_physicalLayerCellIdGroup": r.get("target.physicalLayerCellIdGroup", ""),
            "target_physicalLayerSubCellId": r.get("target.physicalLayerSubCellId", ""),
            "cositedCell": cosited,
        }
        for k, v in sets.items():
            i = _idx_safe(headers, k)
            if i is not None:
                linha[i] = v
        return linha
    _gerar_vizinhas_generico(
        aba_origem="Resultado_Vizinhas_5G_4G",
        aba_destino="5G_4G_NEW",
        montar_linha=montar,
        label="GERAR 5G_4G_NEW",
    )


def gerar_vizinhas_multi_5g_5g():
    def montar(headers, r):
        source_ne = str(r.get("source.ne_name", ""))
        target_ne = str(r.get("target.ne_name", ""))
        # mesma estação NÃO entra
        if source_ne[3:] == target_ne[3:]:
            return None
        x2ip = str(r.get("target.x2ip", ""))
        x2ip = x2ip.split("/")[0] if x2ip else ""
        linha = [""] * len(headers)
        sets = {
            "source_cellName": r.get("source.cell_name", ""),
            "target_cellName": r.get("target.cell_name", ""),
            "target_gnodeBName": target_ne,
            "target_gnodeBId": r.get("target.gnodebid", ""),
            "target_gNBIdLength": "27",
            "target_localCellId": r.get("target.cellid", ""),
            "target_mcc": "724",
            "target_mnc": "5",
            "target_arfcnValueGUtranDl": r.get("target.ssb", ""),
            "target_x2Ip": x2ip,
        }
        for k, v in sets.items():
            i = _idx_safe(headers, k)
            if i is not None:
                linha[i] = v
        return linha
    _gerar_vizinhas_generico(
        aba_origem="Resultado_Vizinhas_5G_5G",
        aba_destino="5G_5G_NEW",
        montar_linha=montar,
        label="GERAR 5G_5G_NEW",
    )


def gerar_vizinhas_multi_3g():
    """Geração multi-elemento para 3G:
       - Relações INTRA-RNC (source.rncid == target.rncid) → aba 3G_3G
         com IDA (A→B) e VOLTA (B→A).
       - Relações INTER-RNC (RNC diferente) → aba 3G_EXT_3G com PSC,
         RNC ID, LAC, RAC, ARFCN, CPICH power, etc.
    """
    from openpyxl import load_workbook

    print("\n=== GERAR 3G (3G_3G IDA+VOLTA + 3G_EXT_3G) ===")

    raw = input(
        "👉 Digite os elementos (source.ne_name) separados por vírgula: "
    ).strip()
    if not raw:
        print("⚠️ Nenhum elemento informado.")
        return
    elementos = [e.strip() for e in raw.split(",") if e.strip()]
    if not elementos:
        print("⚠️ Nenhum elemento válido.")
        return

    df_all = backend._ler_sheet_df_safe(backend.ARQUIVO_DESTINO,
                                        "Resultado_Vizinhas_3G")
    if df_all.empty:
        print("⚠️ Aba Resultado_Vizinhas_3G vazia.")
        return
    if "source.ne_name" not in df_all.columns:
        print("⚠️ Coluna 'source.ne_name' não encontrada.")
        return

    try:
        wb = load_workbook(backend.ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro ao abrir destino: {e}")
        return

    # Aba interna (3G_3G) — sempre existe
    if "3G_3G" not in wb.sheetnames:
        print("⚠️ Aba 3G_3G não existe.")
        return
    ws_3g = wb["3G_3G"]
    backend._limpar_aba_preservar_header(ws_3g)
    headers_3g = [c.value for c in ws_3g[1]]

    # Aba externa (3G_EXT_3G) — pode não existir em arquivos antigos
    ws_ext = None
    headers_ext: List[str] = []
    if "3G_EXT_3G" in wb.sheetnames:
        ws_ext = wb["3G_EXT_3G"]
        backend._limpar_aba_preservar_header(ws_ext)
        headers_ext = [c.value for c in ws_ext[1]]
    else:
        print("ℹ️ Aba 3G_EXT_3G não encontrada — relações externas serão ignoradas.")

    pares_3g_vistos = set()
    pares_ext_vistos = set()
    total_3g = 0
    total_ext = 0

    # --------- Mapa DL UARFCN -> (UL UARFCN, freqBand) a partir do dump 3G --
    mapa_dl_3g: Dict[int, Dict[str, Any]] = {}
    df_dump_3g = _carregar_dump("3G")
    if not df_dump_3g.empty:
        cols = {c.lower().strip(): c for c in df_dump_3g.columns}
        c_dl   = cols.get("frequency dl")
        c_ul   = cols.get("frequency ul") or cols.get("uarfcnul")
        c_freq = cols.get("freq")
        if c_dl and c_ul:
            for _, drow in df_dump_3g.iterrows():
                dl = _to_int_safe(drow.get(c_dl))
                ul = _to_int_safe(drow.get(c_ul))
                freq_nom = _to_int_safe(drow.get(c_freq)) if c_freq else None
                if dl and ul and dl not in mapa_dl_3g:
                    mapa_dl_3g[dl] = {
                        "ul": ul,
                        "band": MAP_FREQBAND_3G.get(freq_nom, ""),
                    }
    print(f"ℹ️ Mapa 3G DL→UL: {len(mapa_dl_3g)} portadora(s) únicas do dump.")

    def _gravar_ext(src_cell, tgt_cell, r_target_data):
        """Grava 1 linha em 3G_EXT_3G se ainda não existe."""
        par = (src_cell, tgt_cell)
        if par in pares_ext_vistos:
            return False
        pares_ext_vistos.add(par)
        linha = [""] * len(headers_ext)

        dl_arfcn = r_target_data.get("cell_frequency", "")
        dl_int = _to_int_safe(dl_arfcn)
        ul_arfcn = ""
        band = ""
        if dl_int and dl_int in mapa_dl_3g:
            ul_arfcn = str(mapa_dl_3g[dl_int]["ul"])
            band = str(mapa_dl_3g[dl_int]["band"])

        sets = {
            "source_cellName":          src_cell,
            "target_cellName":          tgt_cell,
            "target_rncName":           r_target_data.get("rncname", ""),
            "target_cellId":            r_target_data.get("cellid", ""),
            "target_lac":               r_target_data.get("lac", ""),
            "target_rac":               r_target_data.get("rac", ""),
            "target_psc":               r_target_data.get("psc", ""),
            "target_band":              band,
            "target_arfcnDl":           dl_arfcn,
            "target_arfcnUl":           ul_arfcn,
            "target_primaryCpichPower": r_target_data.get("cpichpower", ""),
        }
        for k, v in sets.items():
            i = _idx_safe(headers_ext, k)
            if i is not None:
                linha[i] = v
        ws_ext.append(linha)
        return True

    for elemento in elementos:
        # Pega TODAS as linhas onde o elemento aparece como source OU target
        df_src = df_all[df_all["source.ne_name"].astype(str) == elemento]
        df_tgt = df_all[df_all["target.ne_name"].astype(str) == elemento]
        if df_src.empty and df_tgt.empty:
            print(f"  · {elemento}: sem relações (pulando)")
            continue

        n_intra = 0
        n_ext_ida = 0      # meu_site → vizinho
        n_ext_volta = 0    # vizinho → meu_site (a VOLTA pedida)

        # -------- 1) Relações em que o elemento é o SOURCE ---------------
        for _, r in df_src.iterrows():
            src_rncid = str(r.get("source.rncid", "")).strip()
            tgt_rncid = str(r.get("target.rncid", "")).strip()
            src_cell  = str(r.get("source.cell_name", "")).strip()
            tgt_cell  = str(r.get("target.cell_name", "")).strip()
            if not src_cell or not tgt_cell:
                continue

            mesma_rnc = src_rncid != "" and src_rncid == tgt_rncid

            if mesma_rnc:
                # INTRA-RNC → 3G_3G com IDA + VOLTA
                for par in ((src_cell, tgt_cell), (tgt_cell, src_cell)):
                    if par in pares_3g_vistos:
                        continue
                    pares_3g_vistos.add(par)
                    linha = [""] * len(headers_3g)
                    i_s = _idx_safe(headers_3g, "source_cellName")
                    i_t = _idx_safe(headers_3g, "target_cellName")
                    if i_s is not None:
                        linha[i_s] = par[0]
                    if i_t is not None:
                        linha[i_t] = par[1]
                    ws_3g.append(linha)
                    n_intra += 1
            else:
                # INTER-RNC → 3G_EXT_3G (meu_site → vizinho, dados do target = vizinho)
                if ws_ext is None:
                    continue
                target_data = {
                    "rncname":        r.get("target.rncname", ""),
                    "cellid":         r.get("target.cellid", ""),
                    "lac":            r.get("target.lac", ""),
                    "rac":            r.get("target.rac", ""),
                    "psc":            r.get("target.psc", ""),
                    "cell_frequency": r.get("target.cell_frequency", ""),
                    "cpichpower":     r.get("target.cpichpower", ""),
                }
                if _gravar_ext(src_cell, tgt_cell, target_data):
                    n_ext_ida += 1

        # -------- 2) Relações em que o elemento é o TARGET (VOLTA externa)
        # Aqui o "outro lado" (source da base) é o vizinho externo, e o meu
        # site está como target → invertemos pra montar "vizinho → meu site",
        # com dados do target (na aba 3G_EXT_3G) sendo agora os MEUS dados.
        if ws_ext is not None:
            for _, r in df_tgt.iterrows():
                src_rncid = str(r.get("source.rncid", "")).strip()
                tgt_rncid = str(r.get("target.rncid", "")).strip()
                src_cell  = str(r.get("source.cell_name", "")).strip()
                tgt_cell  = str(r.get("target.cell_name", "")).strip()
                if not src_cell or not tgt_cell:
                    continue
                mesma_rnc = src_rncid != "" and src_rncid == tgt_rncid
                if mesma_rnc:
                    # se intra-RNC, o passo 1 (quando outro elemento for selecionado)
                    # já cobre, ou já foi gravado por IDA+VOLTA. Pula aqui.
                    continue
                # Inversão: novo source = src_cell (vizinho externo), novo target = tgt_cell (meu site).
                # Dados do "target" agora são os DADOS DO MEU SITE — vêm das colunas "source.*"
                meus_dados = {
                    "rncname":        r.get("source.rncname", ""),
                    "cellid":         r.get("source.cellid", ""),
                    "lac":            r.get("source.lac", ""),
                    "rac":            r.get("source.rac", ""),
                    "psc":            r.get("source.psc", ""),
                    "cell_frequency": r.get("source.cell_frequency", ""),
                    "cpichpower":     r.get("source.cpichpower", ""),
                }
                if _gravar_ext(src_cell, tgt_cell, meus_dados):
                    n_ext_volta += 1

        total_3g += n_intra
        total_ext += n_ext_ida + n_ext_volta
        print(f"  · {elemento}: {n_intra} intra-RNC (IDA+VOLTA) + "
              f"{n_ext_ida} externa(s) IDA + {n_ext_volta} externa(s) VOLTA")

    try:
        wb.save(backend.ARQUIVO_DESTINO)
        print(f"\n✅ 3G_3G:     {total_3g} relações (IDA+VOLTA)")
        if ws_ext is not None:
            print(f"✅ 3G_EXT_3G: {total_ext} relações externas")
    except Exception as e:
        print(f"⚠️ Erro ao salvar: {e}")



# ---------------------------------------------------------------------------
# DUMP da rede — armazenado em arquivo separado p/ não inflar o RF_Plan_CGI
# ---------------------------------------------------------------------------
DUMP_FILENAME = "Dump_Rede.xlsx"
# Cache binário em Parquet (50× mais rápido que xlsx pra ler). É gerado
# automaticamente ao importar o dump e fica numa subpasta cache/.
DUMP_CACHE_DIR = "cache"

# Mapeamento padrão de banda nominal (MHz) → freqBand 3GPP para UMTS 3G
MAP_FREQBAND_3G = {
    700:  17,
    850:  5,
    900:  8,
    1800: 3,
    1900: 2,
    2100: 1,
    2500: 7,
    2600: 7,
}


def _caminho_dump() -> str:
    return str(THIS_DIR / DUMP_FILENAME)


def _caminho_dump_parquet(tecnologia: str) -> str:
    """Caminho do arquivo Parquet em cache para uma tecnologia (3G/4G/5G)."""
    cache_dir = THIS_DIR / DUMP_CACHE_DIR
    return str(cache_dir / f"dump_{tecnologia.lower()}.parquet")


def _salvar_dump_parquet(tecnologia: str, df) -> bool:
    """Salva o DataFrame da tecnologia em Parquet. Retorna True em sucesso."""
    try:
        cache_dir = THIS_DIR / DUMP_CACHE_DIR
        cache_dir.mkdir(exist_ok=True)
        path = _caminho_dump_parquet(tecnologia)
        df.to_parquet(path, engine="pyarrow", compression="snappy", index=False)
        return True
    except Exception as e:
        print(f"⚠️ Falha ao salvar parquet {tecnologia}: {e}")
        return False


# Cache em memória pra evitar reler o dump a cada operação
_DUMP_CACHE: Dict[str, Any] = {"3G": None, "4G": None, "5G": None, "_mtime": None}


def _carregar_dump(tecnologia: str):
    """Lê uma tecnologia (3G/4G/5G) do dump. Estratégia:
       1) Tenta Parquet em cache/ — 50× mais rápido
       2) Fallback para xlsx (Dump_Rede.xlsx) e gera o Parquet
       3) DataFrame vazio se nada disponível
    """
    import pandas as pd
    parquet_path = _caminho_dump_parquet(tecnologia)
    xlsx_path = _caminho_dump()

    # mtime de referência (parquet se existir, senão xlsx)
    ref_path = parquet_path if os.path.exists(parquet_path) else xlsx_path
    if not os.path.exists(ref_path):
        return pd.DataFrame()
    try:
        mtime = os.path.getmtime(ref_path)
    except Exception:
        mtime = None

    # invalida cache se mudou
    if _DUMP_CACHE.get("_mtime") != mtime:
        for k in ("3G", "4G", "5G"):
            _DUMP_CACHE[k] = None
        _DUMP_CACHE["_mtime"] = mtime

    if _DUMP_CACHE.get(tecnologia) is None:
        df = None
        # 1) tenta parquet
        if os.path.exists(parquet_path):
            try:
                df = pd.read_parquet(parquet_path, engine="pyarrow")
                df = df.fillna("").astype(str)
            except Exception as e:
                print(f"⚠️ Erro lendo parquet {tecnologia} ({e}). Tentando xlsx…")
                df = None
        # 2) fallback xlsx + gera parquet
        if df is None and os.path.exists(xlsx_path):
            try:
                df = pd.read_excel(xlsx_path, sheet_name=tecnologia, dtype=str).fillna("")
                _salvar_dump_parquet(tecnologia, df)
            except Exception as e:
                print(f"⚠️ Erro lendo dump {tecnologia}: {e}")
                df = pd.DataFrame()
        if df is None:
            df = pd.DataFrame()
        _DUMP_CACHE[tecnologia] = df
    return _DUMP_CACHE[tecnologia]


def importar_dump_rede():
    """Importa o network_config_export*.xlsx (3 abas: 3G, 4G, 5G) para
    Dump_Rede.xlsx ao lado do RF_Plan_CGI.xlsx. SOBRESCREVE a base atual.
    A data do último import fica em CONFIG (~/.rf_plan_config.json).
    """
    import pandas as pd
    from openpyxl import Workbook

    print("\n=== IMPORTAR DUMP DA REDE ===")

    origem = backend.escolher_arquivo_entrada(
        "Selecione o arquivo network_config_export (dump da rede)"
    )
    if not origem:
        print("⚠️ Nenhum arquivo selecionado.")
        return

    print(f"Lendo dump de: {origem}")
    print("(Pode demorar — o arquivo costuma ter 100k+ linhas)")

    abas_esperadas = ["3G", "4G", "5G"]
    try:
        xls = pd.ExcelFile(origem)
    except Exception as e:
        print(f"❌ Erro ao abrir arquivo: {e}")
        return

    presentes = [s for s in abas_esperadas if s in xls.sheet_names]
    if not presentes:
        print(f"❌ Nenhuma das abas esperadas {abas_esperadas} encontrada.")
        print(f"   Abas no arquivo: {xls.sheet_names}")
        return

    # Cria/sobrescreve Dump_Rede.xlsx
    destino = _caminho_dump()
    wb = Workbook()
    # remove sheet default
    wb.remove(wb.active)
    total_linhas = 0
    dfs_lidos = {}
    for aba in presentes:
        try:
            df = pd.read_excel(origem, sheet_name=aba, dtype=str).fillna("")
        except Exception as e:
            print(f"  ⚠️ Erro lendo aba {aba}: {e}")
            continue
        ws = wb.create_sheet(aba)
        ws.append(list(df.columns))
        for row in df.itertuples(index=False, name=None):
            ws.append(list(row))
        total_linhas += len(df)
        dfs_lidos[aba] = df
        # Salva também em Parquet (cache rápido)
        ok_pq = _salvar_dump_parquet(aba, df)
        msg_pq = " (+parquet)" if ok_pq else ""
        print(f"  ✅ {aba}: {len(df):,} linhas{msg_pq}")

    # ------- Abas agregadas (poucas linhas, fácil de inspecionar) -------
    # Bandas_3G: pares únicos (DL UARFCN, UL UARFCN, Freq, freqBand)
    # Bandas_4G: pares únicos (DL EARFCN, UL EARFCN, Freq, freqBand, BW)
    # Bandas_5G: pares únicos (DL NARFCN, SSB, Freq, band, BW, SCS)
    def _agregar_3g(df):
        # Pega só colunas que EXISTEM (defensivo — colunas do export podem mudar)
        cols_quero = ["Freq", "frequency DL", "frequency UL", "uarfcnUl"]
        cols_have = [c for c in cols_quero if c in df.columns]
        if "frequency DL" not in cols_have:
            return None
        sub = df[cols_have].copy()
        sub = sub.replace("", pd.NA).dropna(subset=["frequency DL"]).drop_duplicates()
        # freqBand inferido a partir do mapa, se houver coluna 'Freq'
        if "Freq" in sub.columns:
            sub["freqBand"] = sub["Freq"].apply(
                lambda v: MAP_FREQBAND_3G.get(_to_int_safe(v), ""))
            return sub.sort_values("Freq")
        return sub.sort_values("frequency DL")

    def _agregar_4g(df):
        cols_quero = ["Freq", "frequency DL", "earfcnUl", "freqBand", "bw"]
        cols_have = [c for c in cols_quero if c in df.columns]
        if "frequency DL" not in cols_have:
            return None
        sub = df[cols_have].copy().replace("", pd.NA).dropna(subset=["frequency DL"]).drop_duplicates()
        if "Freq" in cols_have:
            return sub.sort_values("Freq")
        return sub.sort_values("frequency DL")

    def _agregar_5g(df):
        cols_quero = ["Freq", "arfcnDl", "ssb", "band", "bw", "subCarrierSpacing"]
        cols_have = [c for c in cols_quero if c in df.columns]
        if "arfcnDl" not in cols_have:
            return None
        sub = df[cols_have].copy().replace("", pd.NA).dropna(subset=["arfcnDl"]).drop_duplicates()
        if "Freq" in cols_have:
            return sub.sort_values("Freq")
        return sub.sort_values("arfcnDl")

    # Tenta gerar abas agregadas — qualquer erro é apenas avisado
    # (NÃO aborta o import, o dump principal já foi salvo nas abas brutas).
    agregados = {}
    for tec, func in (("3G", _agregar_3g), ("4G", _agregar_4g), ("5G", _agregar_5g)):
        if tec not in dfs_lidos:
            continue
        try:
            agregados[f"Bandas_{tec}"] = func(dfs_lidos[tec])
        except Exception as e:
            print(f"  ⚠️ Falha ao agregar Bandas_{tec} (ignorando): {e}")
            agregados[f"Bandas_{tec}"] = None

    for nome_aba, df_agg in agregados.items():
        if df_agg is None or df_agg.empty:
            continue
        try:
            ws = wb.create_sheet(nome_aba)
            ws.append(list(df_agg.columns))
            for row in df_agg.itertuples(index=False, name=None):
                ws.append([str(v) if v is not pd.NA else "" for v in row])
            print(f"  📚 {nome_aba}: {len(df_agg)} portadora(s) únicas")
        except Exception as e:
            print(f"  ⚠️ Falha ao gravar aba {nome_aba} (ignorando): {e}")

    try:
        wb.save(destino)
        print(f"\n💾 Dump salvo em {destino}")
        print(f"   Total: {total_linhas:,} linhas em {len(presentes)} abas + {len(agregados)} agregadas")
    except Exception as e:
        print(f"❌ Erro ao salvar {destino}: {e}")
        return

    # invalida cache
    for k in ("3G", "4G", "5G"):
        _DUMP_CACHE[k] = None
    _DUMP_CACHE["_mtime"] = None

    # registra data do import
    CONFIG["dump_ultimo_import"] = datetime.now().strftime("%d/%m/%Y %H:%M")
    CONFIG["dump_arquivo_origem"] = origem
    salvar_config(CONFIG)

    logger.info("Dump importado: %s linhas (origem=%s)", total_linhas, origem)


def _normalizar(s: Any) -> str:
    return str(s).strip() if s is not None else ""


# ---------------------------------------------------------------------------
# Geração 4G_4G entre elementos diferentes da mesma estação
# ---------------------------------------------------------------------------
def gerar_vizinhas_multi_4g_4g():
    """Pra 1+ estações:
    - Pega elementos (eNodeBs) na mesma ESTACAO de 3 fontes:
      1) 4G_Scripting (linhas a serem inseridas — novos)
      2) Aba 4G do RF_Plan_CGI (existentes do plano)
      3) Dump_Rede 4G (rede em produção)
    - Para cada PAR de elementos diferentes (A, B) na mesma estação:
      Gera todas as combinações célula_A → célula_B em 4G_4G_NEW (com IDA + VOLTA).
    """
    import pandas as pd
    from openpyxl import load_workbook

    print("\n=== GERAR 4G_4G_NEW (entre elementos da mesma estação) ===")

    raw = input("👉 Digite as estações (separadas por vírgula): ").strip()
    if not raw:
        print("⚠️ Nenhuma estação informada.")
        return
    estacoes = [e.strip() for e in raw.split(",") if e.strip()]

    # ------------- 1) Coletar células por elemento ------------------
    # estrutura: estacao -> {elemento: [ {cellName, cellId, tac, earfcnDl, pcig, pcis, mcc, mnc} ]}
    coleta: Dict[str, Dict[str, list]] = {est: {} for est in estacoes}

    def _add_cell(est, elem, cellName, cellId="", tac="", earfcnDl="", pcig="", pcis="", mcc="724", mnc="5"):
        if not est or not elem or not cellName:
            return
        coleta.setdefault(est, {}).setdefault(elem, []).append({
            "cellName": _normalizar(cellName),
            "cellId":   _normalizar(cellId),
            "tac":      _normalizar(tac),
            "earfcnDl": _normalizar(earfcnDl),
            "pcig":     _normalizar(pcig),
            "pcis":     _normalizar(pcis),
            "mcc":      _normalizar(mcc) or "724",
            "mnc":      _normalizar(mnc) or "5",
            "enbId":    "",  # preenche depois
        })

    # Normaliza nome de estação pra comparação (uppercase + strip)
    estacoes_norm = {e.strip().upper() for e in estacoes}

    def _est_bate(valor_celula) -> bool:
        return str(valor_celula or "").strip().upper() in estacoes_norm

    def _contar_total_celulas():
        return sum(len(cells) for elems in coleta.values() for cells in elems.values())

    # ----- Fonte 1: 4G_Scripting -----
    df_scr = backend._ler_sheet_df_safe(backend.ARQUIVO_DESTINO, "4G_Scripting")
    antes = _contar_total_celulas()
    if not df_scr.empty:
        col_map = {c.upper().strip(): c for c in df_scr.columns}
        c_est  = col_map.get("ESTACAO") or col_map.get("ESTAÇÃO")
        c_enb  = col_map.get("ENODEB") or col_map.get("ENODEBNAME")
        c_cell = col_map.get("CELLNAME") or col_map.get("CELL_NAME") or col_map.get("CELULA")
        c_cid  = col_map.get("CELLID") or col_map.get("CI") or col_map.get("CELL_ID")
        c_tac  = col_map.get("TAC")
        c_earf = col_map.get("EARFCN_DL") or col_map.get("EARFCNDL") or col_map.get("DL EARFCN") or col_map.get("DL_EARFCN")
        c_pcig = col_map.get("PHYSICALLAYERCELLIDGROUP") or col_map.get("PCI GROUP") or col_map.get("PCI_GROUP")
        c_pcis = col_map.get("PHYSICALLAYERSUBCELLID") or col_map.get("PCI SUB CELL") or col_map.get("PCI_SUB_CELL")
        c_enbid = col_map.get("ENODEBID") or col_map.get("ENB_ID") or col_map.get("ENBID")
        if c_est and c_enb and c_cell:
            for _, r in df_scr.iterrows():
                if not _est_bate(r.get(c_est, "")):
                    continue
                est = _normalizar(r.get(c_est, "")).upper()
                elem = _normalizar(r.get(c_enb, ""))
                cell = _normalizar(r.get(c_cell, ""))
                _add_cell(
                    est, elem, cell,
                    cellId=r.get(c_cid, "") if c_cid else "",
                    tac=r.get(c_tac, "") if c_tac else "",
                    earfcnDl=r.get(c_earf, "") if c_earf else "",
                    pcig=r.get(c_pcig, "") if c_pcig else "",
                    pcis=r.get(c_pcis, "") if c_pcis else "",
                )
                if c_enbid:
                    cells = coleta[est][elem]
                    cells[-1]["enbId"] = _normalizar(r.get(c_enbid, ""))
        else:
            print("ℹ️ 4G_Scripting: cabeçalho mínimo (ESTACAO/ENODEB/CELLNAME) não encontrado, pulando.")
    n1 = _contar_total_celulas() - antes
    print(f"  📄 4G_Scripting: {n1} células coletadas")

    # ----- Fonte 2: aba 4G do RF_Plan -----
    antes = _contar_total_celulas()
    df_4g = backend._ler_sheet_df_safe(backend.ARQUIVO_DESTINO, "4G")
    if not df_4g.empty:
        col_map = {c.upper().strip(): c for c in df_4g.columns}
        c_est   = col_map.get("ESTACAO") or col_map.get("ESTAÇÃO")
        c_enb   = col_map.get("ENODEB")
        c_cell  = col_map.get("CELULA") or col_map.get("CELLNAME")
        c_cid   = col_map.get("CI") or col_map.get("CELLID")
        c_tac   = col_map.get("TAC")
        c_earf  = col_map.get("DL EARFCN") or col_map.get("DL_EARFCN") or col_map.get("EARFCN")
        c_pcig  = col_map.get("PCI GROUP") or col_map.get("PCI_GROUP")
        c_pcis  = col_map.get("PCI SUB CELL") or col_map.get("PCI_SUB_CELL")
        c_enbid = col_map.get("ENBID") or col_map.get("ENODEBID")
        if c_est and c_enb and c_cell:
            for _, r in df_4g.iterrows():
                if not _est_bate(r.get(c_est, "")):
                    continue
                est = _normalizar(r.get(c_est, "")).upper()
                elem = _normalizar(r.get(c_enb, ""))
                cell = _normalizar(r.get(c_cell, ""))
                if not (elem and cell):
                    continue
                ja = any(
                    c["cellName"] == cell
                    for c in coleta.get(est, {}).get(elem, [])
                )
                if ja:
                    continue
                _add_cell(
                    est, elem, cell,
                    cellId=r.get(c_cid, "") if c_cid else "",
                    tac=r.get(c_tac, "") if c_tac else "",
                    earfcnDl=r.get(c_earf, "") if c_earf else "",
                    pcig=r.get(c_pcig, "") if c_pcig else "",
                    pcis=r.get(c_pcis, "") if c_pcis else "",
                )
                if c_enbid:
                    cells = coleta[est][elem]
                    cells[-1]["enbId"] = _normalizar(r.get(c_enbid, ""))
    n2 = _contar_total_celulas() - antes
    print(f"  📄 Aba 4G (plano):    {n2} células coletadas")

    # ----- Fonte 3: Dump_Rede 4G (rede existente) -----
    antes = _contar_total_celulas()
    df_dump = _carregar_dump("4G")
    if df_dump.empty:
        print("  🗄 Dump 4G: ARQUIVO NÃO ENCONTRADO ou vazio "
              "(rode 'Importar Dump da Rede' primeiro).")
    else:
        col_map = {c.lower().strip(): c for c in df_dump.columns}
        c_est   = col_map.get("estação") or col_map.get("estacao")
        c_enb   = col_map.get("nename")
        c_cell  = col_map.get("cellname")
        c_cid   = col_map.get("cellid")
        c_tac   = col_map.get("tac")
        c_earf  = col_map.get("frequency dl")   # ← FIX: era 'freq' (banda nominal)
        c_pcig  = col_map.get("physicallayercellidgroup")
        c_pcis  = col_map.get("physicallayersubcellid")
        c_enbid = col_map.get("enodebid")

        if not c_est:
            print(f"  🗄 Dump 4G: coluna 'Estação' não encontrada. "
                  f"Colunas disponíveis: {list(df_dump.columns)[:8]}...")
        elif not c_enb or not c_cell:
            print(f"  🗄 Dump 4G: falta neName/cellName.")
        else:
            # Filtra por estação (case-insensitive, ignorando espaços)
            mask = df_dump[c_est].astype(str).str.strip().str.upper().isin(estacoes_norm)
            sub = df_dump[mask]
            print(f"  🗄 Dump 4G: {len(sub)} linhas para as estações pedidas")
            for _, r in sub.iterrows():
                est = _normalizar(r.get(c_est, "")).upper()
                elem = _normalizar(r.get(c_enb, ""))
                cell = _normalizar(r.get(c_cell, ""))
                if not (est and elem and cell):
                    continue
                ja = any(
                    c["cellName"] == cell
                    for c in coleta.get(est, {}).get(elem, [])
                )
                if ja:
                    continue
                _add_cell(
                    est, elem, cell,
                    cellId=r.get(c_cid, "") if c_cid else "",
                    tac=r.get(c_tac, "") if c_tac else "",
                    earfcnDl=r.get(c_earf, "") if c_earf else "",
                    pcig=r.get(c_pcig, "") if c_pcig else "",
                    pcis=r.get(c_pcis, "") if c_pcis else "",
                )
                if c_enbid:
                    cells = coleta[est][elem]
                    cells[-1]["enbId"] = _normalizar(r.get(c_enbid, ""))
    n3 = _contar_total_celulas() - antes
    print(f"  🗄 Dump 4G:           {n3} células novas (após deduplicação)")

    # ------------- 2) Gerar combinações em 4G_4G_NEW ------------------
    try:
        wb = load_workbook(backend.ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro ao abrir destino: {e}")
        return
    if "4G_4G_NEW" not in wb.sheetnames:
        print("❌ Aba 4G_4G_NEW não existe. Crie a aba primeiro.")
        return
    ws = wb["4G_4G_NEW"]

    # Remove a coluna 'cositedCell' se existir — todas as linhas geradas aqui
    # são, por definição, co-site (mesma estação), então a coluna é redundante.
    headers_pre = [c.value for c in ws[1]]
    if "cositedCell" in headers_pre:
        col_idx = headers_pre.index("cositedCell") + 1
        ws.delete_cols(col_idx)
        print("ℹ️ Coluna 'cositedCell' removida da aba 4G_4G_NEW (redundante).")

    backend._limpar_aba_preservar_header(ws)
    headers = [c.value for c in ws[1]]

    def _nome_elemento(nome: str) -> str:
        """Retorna o nome do elemento SEM o 'E' inicial dos eNodeBs do dump
        (ex: 'EBATQO02' -> 'BATQO02', 'M1SJ1_SP' -> 'M1SJ1_SP').
        """
        s = str(nome or "").strip()
        if len(s) > 1 and s[0].upper() == "E" and s[1].isalnum():
            # só remove 'E' se o resto começa com letra/dígito (evita falso positivo)
            return s[1:]
        return s

    total = 0
    for est in estacoes:
        elementos = coleta.get(est, {})
        if len(elementos) < 2:
            print(f"  · {est}: encontrados {len(elementos)} elemento(s) — precisa de 2+ (pulando)")
            continue
        elem_list = list(elementos.keys())
        print(f"  · {est}: {len(elem_list)} elementos — {elem_list}")

        # Pra cada par ordenado (A, B) com A != B
        n_est = 0
        for i, A in enumerate(elem_list):
            for B in elem_list:
                if A == B:
                    continue
                B_nome = _nome_elemento(B)
                # propaga enbId compartilhado se existir
                enb_id_B = ""
                for cb in elementos[B]:
                    if cb["enbId"]:
                        enb_id_B = cb["enbId"]
                        break
                for ca in elementos[A]:
                    for cb in elementos[B]:
                        linha = [""] * len(headers)
                        sets = {
                            "source_cellName":              ca["cellName"],
                            "target_cellName":              cb["cellName"],
                            "target_enodeBName":            B_nome,
                            "target_enodeBId":              cb["enbId"] or enb_id_B,
                            "target_cellId":                cb["cellId"],
                            "target_mcc":                   cb["mcc"],
                            "target_mnc":                   cb["mnc"],
                            "target_tac":                   cb["tac"],
                            "target_earfcnDl":              cb["earfcnDl"],
                            "target_physicalLayerCellIdGroup": cb["pcig"],
                            "target_physicalLayerSubCellId":   cb["pcis"],
                        }
                        for k, v in sets.items():
                            if k in headers:
                                linha[headers.index(k)] = v
                        ws.append(linha)
                        n_est += 1
        print(f"    → {n_est} relações geradas")
        total += n_est

    try:
        wb.save(backend.ARQUIVO_DESTINO)
        print(f"\n✅ 4G_4G_NEW: {total} relações em {len(estacoes)} estação(ões).")
    except Exception as e:
        print(f"❌ Erro ao salvar: {e}")


# ---------------------------------------------------------------------------
# Auto-preencher canais ao importar CGI (usa Dump_Rede como referência)
# ---------------------------------------------------------------------------
def _extrair_banda_num(valor) -> Optional[int]:
    """Extrai o NÚMERO de banda de strings como 'L-700', '2600', 'S-3500',
    '700 MHz'. Retorna None se não encontrar.
    """
    if valor is None:
        return None
    import re as _re
    m = _re.search(r"\d{3,5}", str(valor))
    return int(m.group()) if m else None


def _to_int_safe(v) -> Optional[int]:
    try:
        s = str(v).strip()
        if not s:
            return None
        return int(float(s))
    except Exception:
        return None


def gerar_sites_ferramenta_vizinha_com_export():
    """Versão estendida do gerador de Sites_Ferramenta_Vizinha:
       1) Executa o backend original (preenche aba no RF_Plan_CGI)
       2) Copia o template cellInfoTemplateV00.xlsx
       3) Cola os dados gerados na aba 'data' do template
       4) Salva como cellInfo_AAAA-MM-DD_HHMMSS.xlsx na pasta
          configurada (padrão: Templates Ericsson do OneDrive Claro)
    """
    import shutil
    from openpyxl import load_workbook

    # 1) Gera os dados normalmente
    backend.gerar_sites_ferramenta_vizinha()

    print("\n=== EXPORTAR PARA TEMPLATE ERICSSON ===")

    # Pasta inicial para o diálogo de salvar (última usada ou padrão)
    padrao = (r"C:\Users\Nícholas Dias NG\ngsolutions.com.br"
              r"\Claro Projetos - Documentos\RF\Templates Ericsson")
    initial_dir = CONFIG.get("pasta_template_ericsson", "")
    if not initial_dir or not os.path.isdir(initial_dir):
        if os.path.isdir(padrao):
            initial_dir = padrao
        else:
            initial_dir = str(THIS_DIR)

    # Template local (vem dentro da pasta do programa)
    template_path = THIS_DIR / "cellInfoTemplateV00.xlsx"
    if not template_path.exists():
        print(f"❌ Template não encontrado em {template_path}")
        print("   Coloque o arquivo cellInfoTemplateV00.xlsx ao lado do programa.")
        return

    # Lê os dados gerados na aba Sites_Ferramenta_Vizinha do RF_Plan_CGI
    # (antes de definir o nome — precisamos coletar as estações pra montar o nome)
    try:
        wb_src = load_workbook(backend.ARQUIVO_DESTINO, read_only=True)
    except Exception as e:
        print(f"❌ Erro abrindo RF_Plan_CGI: {e}")
        return

    if "Sites_Ferramenta_Vizinha" not in wb_src.sheetnames:
        print("❌ Aba 'Sites_Ferramenta_Vizinha' não existe.")
        wb_src.close()
        return

    ws_src = wb_src["Sites_Ferramenta_Vizinha"]
    headers_src = [c.value for c in next(ws_src.iter_rows(min_row=1, max_row=1))]
    linhas_dados = []
    for row in ws_src.iter_rows(min_row=2, values_only=True):
        if any(v not in (None, "") for v in row):
            linhas_dados.append(row)
    wb_src.close()

    if not linhas_dados:
        print("⚠️ Aba Sites_Ferramenta_Vizinha está vazia. Nada a exportar.")
        return

    # Coleta as estações únicas da coluna 'station_name' (col 1) p/ formar o nome
    try:
        idx_station = headers_src.index("station_name")
    except ValueError:
        idx_station = 0
    estacoes_set = []
    for row in linhas_dados:
        v = row[idx_station] if idx_station < len(row) else None
        if v and str(v).strip():
            est = str(v).strip()
            if est not in estacoes_set:
                estacoes_set.append(est)

    # Monta sufixo do nome do arquivo
    if estacoes_set:
        sufixo = "_".join(estacoes_set)
        # protege contra nomes inválidos no Windows
        for ch in r'<>:"/\|?*':
            sufixo = sufixo.replace(ch, "")
        # se ficar muito longo (>80), corta
        if len(sufixo) > 80:
            sufixo = sufixo[:80]
        nome_saida = f"cellInfoTemplateV00_{sufixo}.xlsx"
    else:
        nome_saida = "cellInfoTemplateV00_SEM_ESTACAO.xlsx"

    # Sempre pergunta ao usuário onde salvar (pré-preenche pasta e nome)
    saida = filedialog.asksaveasfilename(
        title="Salvar Template Vizinha como...",
        defaultextension=".xlsx",
        initialdir=initial_dir,
        initialfile=nome_saida,
        filetypes=[("Excel files", "*.xlsx")],
    )
    if not saida:
        print("⚠️ Cancelado pelo usuário.")
        return
    # Lembra a pasta escolhida para a próxima vez
    destino_dir = os.path.dirname(saida)
    CONFIG["pasta_template_ericsson"] = destino_dir
    salvar_config(CONFIG)
    nome_saida = os.path.basename(saida)
    sobrescrevendo = os.path.exists(saida)
    if sobrescrevendo:
        print(f"♻️ Sobrescrevendo arquivo existente: {nome_saida}")
    else:
        print(f"📝 Criando novo arquivo: {nome_saida}")
    print(f"📁 Destino: {saida}")

    # Copia o template como base e gravará por cima
    try:
        shutil.copyfile(str(template_path), saida)
    except Exception as e:
        print(f"❌ Erro copiando template: {e}")
        return

    # Abre o template copiado e cola os dados na aba 'data'
    try:
        wb_dest = load_workbook(saida)
    except Exception as e:
        print(f"❌ Erro abrindo cópia do template: {e}")
        return

    if "data" not in wb_dest.sheetnames:
        print("❌ Template inválido — aba 'data' ausente.")
        return

    ws_dest = wb_dest["data"]
    headers_dest = [c.value for c in next(ws_dest.iter_rows(min_row=1, max_row=1))]

    # Limpa linhas de exemplo (mantém só header)
    if ws_dest.max_row > 1:
        ws_dest.delete_rows(2, ws_dest.max_row)

    # Mapeia header_src → coluna_dest pra evitar problemas se ordem mudar
    map_dest_idx = {h: i for i, h in enumerate(headers_dest)}
    src_to_dest = []
    for i, h in enumerate(headers_src):
        src_to_dest.append(map_dest_idx.get(h))

    desconhecidas = [headers_src[i] for i, d in enumerate(src_to_dest) if d is None]
    if desconhecidas:
        print(f"⚠️ Colunas no RF_Plan que não estão no template (ignoradas): "
              f"{desconhecidas}")

    n_linhas = 0
    for row in linhas_dados:
        nova = [None] * len(headers_dest)
        for src_i, val in enumerate(row):
            dest_i = src_to_dest[src_i] if src_i < len(src_to_dest) else None
            if dest_i is not None:
                nova[dest_i] = val
        ws_dest.append(nova)
        n_linhas += 1

    try:
        wb_dest.save(saida)
        print(f"\n✅ Arquivo gerado: {saida}")
        print(f"   {n_linhas} setor(es) gravado(s) na aba 'data'.")
        # Abre a pasta no Explorer pro usuário ver
        _abrir_no_explorer(destino_dir)
    except Exception as e:
        print(f"❌ Erro salvando arquivo final: {e}")


def auto_preencher_canais_pos_import():
    """Após importar CGI, varre 4G/5G/3G e preenche canais vazios buscando
    no Dump_Rede pelo TAC + BANDA (não apenas TAC), pra evitar trazer
    canal errado quando existem células com mesma TAC mas bandas diferentes.

    4G:  filtra dump por TAC + Freq (banda nominal) → preenche
         DL EARFCN (frequency DL), UL EARFCN (earfcnUl), BW, FREQ BAND
    5G:  filtra dump por nrTac + Freq (banda nominal) → preenche
         SSB FREQ (ssb), DL NARFCN (arfcnDl), BW, FREQ BAND
    3G:  filtra dump por lac + Freq (banda nominal) → preenche
         DL UARFCN (frequency DL), UL UARFCN (frequency UL)
    """
    import pandas as pd
    from openpyxl import load_workbook

    print("\n=== AUTO-PREENCHER CANAIS (a partir do Dump_Rede) ===")

    if not os.path.exists(_caminho_dump()):
        print("⚠️ Dump_Rede.xlsx não encontrado. Importe o dump primeiro.")
        return

    raw = input(
        "👉 Digite as estações a preencher separadas por vírgula "
        "(ou '*' para todas): "
    ).strip()
    if not raw:
        print("⚠️ Nenhuma estação informada. Cancelado.")
        return
    if raw == "*":
        estacoes_filtro: Optional[set] = None
        print("ℹ️ Aplicando em TODAS as estações.")
    else:
        estacoes_filtro = {e.strip().upper() for e in raw.split(",") if e.strip()}
        print(f"ℹ️ Estação(ões) alvo: {sorted(estacoes_filtro)}")

    def _linha_passa_filtro(ws_aba, row_idx, i_estacao):
        """True se a linha bate com o filtro de estações (ou se for '*')."""
        if estacoes_filtro is None:
            return True
        if i_estacao is None:
            return True  # se aba não tem coluna ESTACAO, deixa passar
        v = ws_aba.cell(row=row_idx, column=i_estacao).value
        return str(v or "").strip().upper() in estacoes_filtro

    try:
        wb = load_workbook(backend.ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro ao abrir destino: {e}")
        return

    total_alterados = 0

    # ---------- 4G ----------
    if "4G" in wb.sheetnames:
        ws = wb["4G"]
        headers = [c.value for c in ws[1]]
        def idx4(n):
            return headers.index(n) + 1 if n in headers else None
        i_est4  = idx4("ESTACAO") or idx4("ESTAÇÃO")
        i_tac   = idx4("TAC")
        i_banda = idx4("BANDA")
        i_dleq  = idx4("DL EARFCN")
        i_uleq  = idx4("UL EARFCN")
        i_bw    = idx4("BW")
        i_band  = idx4("FREQ BAND")
        df_dump = _carregar_dump("4G")
        if not df_dump.empty and i_tac:
            cols_dump = {c.lower().strip(): c for c in df_dump.columns}
            c_tac     = cols_dump.get("tac")
            c_earfdl  = cols_dump.get("frequency dl")   # ← DL EARFCN real
            c_freqnom = cols_dump.get("freq")           # ← banda nominal
            c_earful  = cols_dump.get("earfcnul")
            c_bw      = cols_dump.get("bw")
            c_band    = cols_dump.get("freqband")
            if c_freqnom:
                df_dump["_freqnom_int"] = df_dump[c_freqnom].apply(_to_int_safe)
            n = 0
            sem_match = 0
            puladas_filtro = 0
            for r in range(2, ws.max_row + 1):
                if not _linha_passa_filtro(ws, r, i_est4):
                    puladas_filtro += 1
                    continue
                tac_v = ws.cell(row=r, column=i_tac).value
                if not tac_v:
                    continue
                banda_v = ws.cell(row=r, column=i_banda).value if i_banda else None
                banda_num = _extrair_banda_num(banda_v)

                hits = df_dump[
                    df_dump[c_tac].astype(str).str.strip() == str(tac_v).strip()
                ] if c_tac else df_dump.iloc[0:0]

                if banda_num is not None and c_freqnom:
                    hits = hits[hits["_freqnom_int"] == banda_num]

                if hits.empty:
                    sem_match += 1
                    continue

                row0 = hits.iloc[0]
                changes = []
                if i_dleq and not ws.cell(row=r, column=i_dleq).value and c_earfdl:
                    ws.cell(row=r, column=i_dleq, value=str(row0[c_earfdl]))
                    changes.append("DL EARFCN")
                if i_uleq and not ws.cell(row=r, column=i_uleq).value and c_earful:
                    ws.cell(row=r, column=i_uleq, value=str(row0[c_earful]))
                    changes.append("UL EARFCN")
                if i_bw and not ws.cell(row=r, column=i_bw).value and c_bw:
                    ws.cell(row=r, column=i_bw, value=str(row0[c_bw]))
                    changes.append("BW")
                if i_band and not ws.cell(row=r, column=i_band).value and c_band:
                    ws.cell(row=r, column=i_band, value=str(row0[c_band]))
                    changes.append("FREQ BAND")
                if changes:
                    n += 1
            print(f"  4G: {n} linhas ajustadas (sem match no dump: {sem_match}, "
                  f"fora do filtro de estação: {puladas_filtro}).")
            total_alterados += n

    # ---------- 5G ----------
    if "5G" in wb.sheetnames:
        ws = wb["5G"]
        headers = [c.value for c in ws[1]]
        def idx5(n):
            return headers.index(n) + 1 if n in headers else None
        i_est5  = idx5("ESTACAO") or idx5("ESTAÇÃO")
        i_tacnr = idx5("TAC_NR")
        i_banda = idx5("BANDA")
        i_ssb   = idx5("SSB FREQ")
        i_narf  = idx5("DL NARFCN")
        i_bw    = idx5("BW")
        i_band  = idx5("FREQ BAND")
        df_dump = _carregar_dump("5G")
        if not df_dump.empty and i_tacnr:
            cols_dump = {c.lower().strip(): c for c in df_dump.columns}
            c_tac     = cols_dump.get("nrtac")
            c_ssb     = cols_dump.get("ssb")
            c_arfdl   = cols_dump.get("arfcndl")        # ← DL NARFCN real
            c_freqnom = cols_dump.get("freq")
            c_bw      = cols_dump.get("bw")
            c_band    = cols_dump.get("band")
            if c_freqnom:
                df_dump["_freqnom_int"] = df_dump[c_freqnom].apply(_to_int_safe)
            n = 0
            sem_match = 0
            puladas_filtro = 0
            primeiro_debug_feito = False
            for r in range(2, ws.max_row + 1):
                if not _linha_passa_filtro(ws, r, i_est5):
                    puladas_filtro += 1
                    continue
                tac_v = ws.cell(row=r, column=i_tacnr).value
                if not tac_v:
                    continue
                banda_v = ws.cell(row=r, column=i_banda).value if i_banda else None
                banda_num = _extrair_banda_num(banda_v)

                hits = df_dump[
                    df_dump[c_tac].astype(str).str.strip() == str(tac_v).strip()
                ] if c_tac else df_dump.iloc[0:0]

                if banda_num is not None and c_freqnom:
                    hits = hits[hits["_freqnom_int"] == banda_num]

                if hits.empty:
                    sem_match += 1
                    continue

                row0 = hits.iloc[0]

                # DEBUG: imprime valores do primeiro match pra conferir
                if not primeiro_debug_feito:
                    ssb_val = row0[c_ssb] if c_ssb else "(coluna ssb não achada)"
                    arfdl_val = row0[c_arfdl] if c_arfdl else "(coluna arfcnDl não achada)"
                    print(f"  🔍 5G debug 1º match (TAC={tac_v}, banda={banda_num}):")
                    print(f"     dump.ssb     = {ssb_val!r}  → SSB FREQ")
                    print(f"     dump.arfcnDl = {arfdl_val!r}  → DL NARFCN")
                    primeiro_debug_feito = True

                changes = []
                if i_ssb and not ws.cell(row=r, column=i_ssb).value and c_ssb:
                    ws.cell(row=r, column=i_ssb, value=str(row0[c_ssb]))
                    changes.append("SSB FREQ")
                if i_narf and not ws.cell(row=r, column=i_narf).value and c_arfdl:
                    ws.cell(row=r, column=i_narf, value=str(row0[c_arfdl]))
                    changes.append("DL NARFCN")
                if i_bw and not ws.cell(row=r, column=i_bw).value and c_bw:
                    ws.cell(row=r, column=i_bw, value=str(row0[c_bw]))
                    changes.append("BW")
                if i_band and not ws.cell(row=r, column=i_band).value and c_band:
                    ws.cell(row=r, column=i_band, value=str(row0[c_band]))
                    changes.append("FREQ BAND")
                if changes:
                    n += 1
            print(f"  5G: {n} linhas ajustadas (sem match no dump: {sem_match}, "
                  f"fora do filtro de estação: {puladas_filtro}).")
            total_alterados += n

    # ---------- 3G ----------
    if "3G" in wb.sheetnames:
        ws = wb["3G"]
        headers = [c.value for c in ws[1]]
        def idx3(n):
            return headers.index(n) + 1 if n in headers else None
        i_est3  = idx3("ESTACAO") or idx3("ESTAÇÃO")
        i_lac   = idx3("LAC_DESTINO") or idx3("LAC")
        i_banda = idx3("BANDA")
        i_dlu   = idx3("DL UARFCN")
        i_ulu   = idx3("UL UARFCN")
        df_dump = _carregar_dump("3G")
        if not df_dump.empty and i_lac:
            cols_dump = {c.lower().strip(): c for c in df_dump.columns}
            c_lac     = cols_dump.get("lac")
            c_dl      = cols_dump.get("frequency dl")
            c_ul      = cols_dump.get("frequency ul")
            c_freqnom = cols_dump.get("freq")
            if c_freqnom:
                df_dump["_freqnom_int"] = df_dump[c_freqnom].apply(_to_int_safe)
            n = 0
            sem_match = 0
            puladas_filtro = 0
            for r in range(2, ws.max_row + 1):
                if not _linha_passa_filtro(ws, r, i_est3):
                    puladas_filtro += 1
                    continue
                lac_v = ws.cell(row=r, column=i_lac).value
                if not lac_v:
                    continue
                banda_v = ws.cell(row=r, column=i_banda).value if i_banda else None
                banda_num = _extrair_banda_num(banda_v)

                hits = df_dump[
                    df_dump[c_lac].astype(str).str.strip() == str(lac_v).strip()
                ] if c_lac else df_dump.iloc[0:0]

                if banda_num is not None and c_freqnom:
                    hits = hits[hits["_freqnom_int"] == banda_num]

                if hits.empty:
                    sem_match += 1
                    continue

                row0 = hits.iloc[0]
                changes = []
                if i_dlu and not ws.cell(row=r, column=i_dlu).value and c_dl:
                    ws.cell(row=r, column=i_dlu, value=str(row0[c_dl]))
                    changes.append("DL UARFCN")
                if i_ulu and not ws.cell(row=r, column=i_ulu).value and c_ul:
                    ws.cell(row=r, column=i_ulu, value=str(row0[c_ul]))
                    changes.append("UL UARFCN")
                if changes:
                    n += 1
            print(f"  3G: {n} linhas ajustadas (sem match no dump: {sem_match}, "
                  f"fora do filtro de estação: {puladas_filtro}).")
            total_alterados += n

    try:
        wb.save(backend.ARQUIVO_DESTINO)
        print(f"\n✅ Auto-preenchimento concluído: {total_alterados} linhas alteradas.")
    except Exception as e:
        print(f"❌ Erro ao salvar: {e}")



# ---------------------------------------------------------------------------
# Janela principal
# ---------------------------------------------------------------------------
class RFPlanGUI(CTkDnD):
    ACOES = {
        "Início": [],  # handler especial → dashboard com cards de status
        "Importar": [
            ("Importar CGI (Novo Modelo)", "importar_cgi_novo_modelo", "📥"),
            ("Importar Dump da Rede", "importar_dump_rede", "🗄"),
            ("Importar Resultado_Vizinhas", "importar_resultado_vizinhas", "🔗"),
            ("Importar Vizinhas 3G", "importar_resultado_vizinhas_3g", "🔗"),
            ("Importar Vizinhas 4G_4G (LTE-LTE)", "importar_resultado_vizinhas_4g_4g", "🔗"),
            ("Importar Vizinhas 4G_5G", "importar_resultado_vizinhas_4g_5g", "🔗"),
            ("Importar Vizinhas 5G (5G_4G + 5G_5G)", "importar_vizinhas_5g_so_base", "🔗"),
        ],
        "Exportar": [
            ("Exportar Plano Completo", "exportar_plano_completo_multiple", "📦"),
        ],
        "Gerar": [
            ("Gerar Scripting (1 estação)", "gerar_scripting_single", "⚙"),
            ("Gerar Scripting (múltiplas)", "gerar_scripting_multi", "⚙"),
            ("Templates NL (1 estação)", "preencher_template_nl", "📝"),
            ("Templates NL (múltiplas)", "preencher_templates_nl_multiplas", "📝"),
            ("Sites Ferramenta Vizinha", "gerar_sites_ferramenta_vizinha_com_export", "🛰"),
        ],
        "Vizinhanças": [
            ("Criar vizinhanças", "criar_vizinhanças", "🌐"),
            ("Gerar Vizinhas 3G (todos)", "preencher_3g_3g_por_resultado_vizinhas", "🌐"),
            ("Gerar Vizinhas 3G", "gerar_vizinhas_multi_3g", "🌐"),
            ("Gerar Vizinhas 4G_4G (mesma estação)", "gerar_vizinhas_multi_4g_4g", "🌐"),
            ("Gerar Vizinhas 4G_4G (por relações)", "gerar_vizinhas_multi_4g_4g_por_relacoes", "🌐"),
            ("Gerar Vizinhas 4G_5G", "gerar_vizinhas_multi_4g_5g", "🌐"),
            ("Gerar Vizinhas 5G_4G", "gerar_vizinhas_multi_5g_4g", "🌐"),
            ("Gerar Vizinhas 5G_5G", "gerar_vizinhas_multi_5g_5g", "🌐"),
        ],
        "Auto-canais": [
            ("Auto-preencher canais (a partir do Dump)", "auto_preencher_canais_pos_import", "📡"),
        ],
        "Gerenciar": [
            ("Remover estação da base (2G/3G/4G/5G)", "remover_cgi", "🗑"),
        ],
    }

    CATEGORIA_CORES = {
        "Início":      ("#64748b", "#475569"),
        "Importar":    ("#2563eb", "#1d4ed8"),
        "Exportar":    ("#16a34a", "#15803d"),
        "Gerar":       ("#9333ea", "#7e22ce"),
        "Vizinhanças": ("#ea580c", "#c2410c"),
        "Auto-canais": ("#0891b2", "#0e7490"),
        "Gerenciar":   ("#dc2626", "#b91c1c"),
    }

    # Mapeamento: função do backend → aba a ler para listar source.ne_name
    ELEMENTO_SHEET_MAP = {
        "preencher_4g_5g_new":                    "Resultado_Vizinhas_4G_5G",
        "preencher_5g_4g_new":                    "Resultado_Vizinhas_5G_4G",
        "preencher_5g_5g_new":                    "Resultado_Vizinhas_5G_5G",
        "criar_vizinhanças":                      "Resultado_Vizinhas",
        "gerar_vizinhas_multi_3g":                "Resultado_Vizinhas_3G",
        "gerar_vizinhas_multi_4g_4g_por_relacoes": "Resultado_Vizinhas_4G_4G",
        "gerar_vizinhas_multi_4g_5g":             "Resultado_Vizinhas_4G_5G",
        "gerar_vizinhas_multi_5g_4g":             "Resultado_Vizinhas_5G_4G",
        "gerar_vizinhas_multi_5g_5g":             "Resultado_Vizinhas_5G_5G",
    }

    def __init__(self):
        super().__init__()

        ctk.set_appearance_mode(CONFIG.get("tema", "dark"))
        ctk.set_default_color_theme("blue")

        self.title("RF Plan CGI — Painel de Controle")
        self.geometry("1180x760")
        self.minsize(980, 660)

        # Estado
        self.fila_log: "queue.Queue[Any]" = queue.Queue()
        self.thread_atual: Optional[threading.Thread] = None
        self.input_resposta: Optional[str] = None
        self.input_evento = threading.Event()
        self.executando = False
        self.categoria_atual = "Início"
        self.ultimo_arquivo_entrada: Optional[str] = None
        self.acao_em_execucao: Optional[str] = None

        try:
            os.chdir(THIS_DIR)
        except Exception:
            pass

        self._construir_layout()
        self._construir_sidebar()
        self._construir_topo()
        self._construir_area_acoes()
        self._construir_painel_log()
        self._construir_status_bar()

        if HAS_DND:
            try:
                self.drop_target_register(DND_FILES)
                self.dnd_bind("<<Drop>>", self._on_drop_arquivo)
            except Exception:
                pass

        self.after(80, self._processar_fila)
        self._registrar_atalhos()
        self._patch_builtins()
        self._patch_escolher_arquivo()
        self.after(5000, self._tick_status)

        self._log("=== RF Plan CGI Painel iniciado ===\n", "info")
        self._log(f"Pasta de trabalho: {THIS_DIR}\n", "muted")
        self._log("Atalhos: Ctrl+1..5 (categorias) · Ctrl+B (backup) · F5 (atualizar) · Ctrl+Q (sair)\n",
                  "muted")
        if HAS_DND:
            self._log("Dica: arraste arquivos .xlsx para a janela.\n", "muted")
        else:
            self._log("(tkinterdnd2 não instalado — drag & drop desativado)\n", "warn")
        logger.info("=== Painel iniciado ===")

    # ---------------- Layout -------------------------------------------------
    def _construir_layout(self):
        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=0)
        self.grid_rowconfigure(1, weight=1)
        self.grid_rowconfigure(2, weight=0)

    def _construir_sidebar(self):
        self.sidebar = ctk.CTkFrame(self, width=200, corner_radius=0)
        self.sidebar.grid(row=0, column=0, rowspan=2, sticky="nsew")
        self.sidebar.grid_propagate(False)

        # ===== RODAPÉ (ancorado ao fundo PRIMEIRO p/ sempre ficar visível) =====
        self.btn_sair = ctk.CTkButton(
            self.sidebar, text="⏻  Sair", height=36, width=170,
            fg_color="#dc2626", hover_color="#b91c1c",
            font=ctk.CTkFont(size=13, weight="bold"),
            corner_radius=8,
            command=self._sair,
        )
        self.btn_sair.pack(side="bottom", padx=14, pady=(4, 12))

        ctk.CTkButton(
            self.sidebar, text="❔  Ajuda / Atalhos", height=30, width=170,
            fg_color="gray35", hover_color="gray25",
            font=ctk.CTkFont(size=12),
            corner_radius=8,
            command=self._mostrar_ajuda,
        ).pack(side="bottom", padx=14, pady=(2, 4))

        # Separador visual
        ctk.CTkFrame(self.sidebar, height=1, fg_color="gray35"
                     ).pack(side="bottom", fill="x", padx=14, pady=(6, 4))

        # Switch de tema
        self.switch_tema = ctk.CTkSwitch(
            self.sidebar, text="Tema escuro",
            command=self._toggle_tema,
        )
        if CONFIG.get("tema", "dark") == "dark":
            self.switch_tema.select()
        else:
            self.switch_tema.deselect()
        self.switch_tema.pack(side="bottom", pady=(4, 4))

        # ===== TOPO (preenche o espaço restante de cima pra baixo) =====
        # Header com logos (NG + Claro)
        self._construir_header_logos(self.sidebar)

        ctk.CTkLabel(self.sidebar, text="RF Plan",
                     font=ctk.CTkFont(size=20, weight="bold")
                     ).pack(pady=(8, 2))
        ctk.CTkLabel(self.sidebar, text="Painel de Controle",
                     font=ctk.CTkFont(size=11),
                     text_color="gray60").pack(pady=(0, 12))

        self.botoes_categoria: dict = {}
        for cat in self.ACOES.keys():
            cor_normal, _ = self.CATEGORIA_CORES[cat]
            btn = ctk.CTkButton(
                self.sidebar, text=cat, height=38, width=170,
                anchor="w", corner_radius=8,
                font=ctk.CTkFont(size=13, weight="bold"),
                fg_color="transparent", text_color=cor_normal,
                hover_color=("gray85", "gray25"),
                command=lambda c=cat: self._selecionar_categoria(c),
            )
            btn.pack(padx=14, pady=3)
            self.botoes_categoria[cat] = btn

    def _construir_header_logos(self, parent):
        """Header da sidebar com logos NG + Claro lado a lado.
        Aceita PNG/JPG. Coloque os arquivos como:
            logo_ng.png      (na pasta do programa)
            logo_claro.png   (na pasta do programa)
        Se não existirem, mostra texto fallback.
        """
        wrap = ctk.CTkFrame(parent, fg_color="transparent")
        wrap.pack(pady=(14, 0), fill="x")
        wrap.grid_columnconfigure((0, 1), weight=1, uniform="logos")

        ng_path = THIS_DIR / "logo_ng.png"
        claro_path = THIS_DIR / "logo_claro.png"

        # Mantém referências fortes p/ não serem coletadas
        if not hasattr(self, "_logo_refs"):
            self._logo_refs = []

        try:
            from PIL import Image  # pillow já vem com customtkinter
            ok_pil = True
        except Exception:
            ok_pil = False

        def _carregar(path: Path, alvo_w: int, alvo_h: int):
            if not ok_pil or not path.exists():
                return None
            try:
                img = Image.open(path)
                # mantém proporção, encaixando na caixa alvo
                img.thumbnail((alvo_w, alvo_h), Image.Resampling.LANCZOS)
                ctk_img = ctk.CTkImage(light_image=img, dark_image=img,
                                       size=img.size)
                self._logo_refs.append(ctk_img)
                return ctk_img
            except Exception as e:
                print(f"⚠️ Falha ao carregar logo {path.name}: {e}")
                return None

        ng_img = _carregar(ng_path, 80, 40)
        claro_img = _carregar(claro_path, 50, 50)

        if ng_img:
            ctk.CTkLabel(wrap, image=ng_img, text="").grid(
                row=0, column=0, padx=4, pady=2, sticky="e")
        else:
            ctk.CTkLabel(wrap, text="nG", font=ctk.CTkFont(size=18, weight="bold"),
                         text_color="#0aa4d0").grid(row=0, column=0, padx=4, sticky="e")

        if claro_img:
            ctk.CTkLabel(wrap, image=claro_img, text="").grid(
                row=0, column=1, padx=4, pady=2, sticky="w")
        else:
            ctk.CTkLabel(wrap, text="Claro", font=ctk.CTkFont(size=14, weight="bold"),
                         text_color="#dc2626").grid(row=0, column=1, padx=4, sticky="w")

    def _construir_topo(self):
        self.topo = ctk.CTkFrame(self, height=110, corner_radius=0)
        self.topo.grid(row=0, column=1, sticky="nsew")
        self.topo.grid_propagate(False)
        self.topo.grid_columnconfigure(0, weight=1)

        # Linha 1 — título + status do arquivo
        linha_titulo = ctk.CTkFrame(self.topo, fg_color="transparent")
        linha_titulo.grid(row=0, column=0, sticky="ew", padx=20, pady=(14, 0))

        self.lbl_categoria = ctk.CTkLabel(
            linha_titulo, text="Importar",
            font=ctk.CTkFont(size=22, weight="bold"),
        )
        self.lbl_categoria.pack(side="left")

        self.lbl_status_arquivo = ctk.CTkLabel(
            linha_titulo, text="", font=ctk.CTkFont(size=12),
            text_color="gray60", anchor="w",
        )
        self.lbl_status_arquivo.pack(side="left", padx=20)

        self.barra_progresso = ctk.CTkProgressBar(linha_titulo, width=200)
        self.barra_progresso.pack(side="right")
        self.barra_progresso.set(0)

        # Linha 2 — toolbar de ações rápidas
        toolbar = ctk.CTkFrame(self.topo, fg_color="transparent")
        toolbar.grid(row=1, column=0, sticky="ew", padx=18, pady=(8, 10))

        ctk.CTkButton(toolbar, text="📂 Abrir destino", width=130, height=28,
                      fg_color="gray35", hover_color="gray25",
                      font=ctk.CTkFont(size=12),
                      command=self._abrir_destino).pack(side="left", padx=4)
        ctk.CTkButton(toolbar, text="🛡 Criar backup", width=130, height=28,
                      fg_color="gray35", hover_color="gray25",
                      font=ctk.CTkFont(size=12),
                      command=self._criar_backup_manual).pack(side="left", padx=4)
        ctk.CTkButton(toolbar, text="📁 Abrir pasta", width=130, height=28,
                      fg_color="gray35", hover_color="gray25",
                      font=ctk.CTkFont(size=12),
                      command=lambda: _abrir_no_explorer(str(THIS_DIR))
                      ).pack(side="left", padx=4)
        ctk.CTkButton(toolbar, text="🔄 Atualizar", width=110, height=28,
                      fg_color="gray35", hover_color="gray25",
                      font=ctk.CTkFont(size=12),
                      command=self._atualizar_status_arquivo
                      ).pack(side="left", padx=4)

        self._atualizar_status_arquivo()

    def _construir_area_acoes(self):
        self.area_acoes_wrap = ctk.CTkFrame(self, corner_radius=0)
        self.area_acoes_wrap.grid(row=1, column=1, sticky="nsew")
        self.area_acoes_wrap.grid_columnconfigure(0, weight=1)
        self.area_acoes_wrap.grid_rowconfigure(0, weight=1)

        # ÚNICO painel scrollable — repopulado quando troca categoria
        self.painel_acoes = ctk.CTkScrollableFrame(
            self.area_acoes_wrap, label_text="", corner_radius=0,
        )
        self.painel_acoes.grid(row=0, column=0, sticky="nsew", padx=20, pady=10)
        self.painel_acoes.grid_columnconfigure((0, 1), weight=1, uniform="cols")

        self._selecionar_categoria("Início")

    # ---------------- Dashboard ---------------------------------------------
    def _construir_dashboard(self, painel: ctk.CTkScrollableFrame):
        """Tela inicial com cards de status do RF_Plan_CGI, do Dump,
        últimas estações trabalhadas e atalhos rápidos.
        """
        from openpyxl import load_workbook as _lw

        painel.grid_columnconfigure((0, 1, 2), weight=1, uniform="dash")

        # ----- Card 1: RF_Plan_CGI ----------
        card1 = self._dash_card(painel, "📄 RF Plan", "#2563eb", row=0, col=0)
        destino = THIS_DIR / backend.ARQUIVO_DESTINO
        if destino.exists():
            info_d = _info_arquivo(str(destino))
            ctk.CTkLabel(card1, text=backend.ARQUIVO_DESTINO,
                         font=ctk.CTkFont(size=12, weight="bold"),
                         anchor="w").pack(fill="x", padx=14, pady=(2, 0))
            ctk.CTkLabel(card1, text=f"{info_d['tamanho']} · {info_d['modificado']}",
                         font=ctk.CTkFont(size=10), text_color="gray60",
                         anchor="w").pack(fill="x", padx=14, pady=(0, 6))
            # contagem rápida das abas principais
            try:
                wb = _lw(str(destino), read_only=True)
                contagens = []
                for sh in ["2G", "3G", "4G", "5G"]:
                    if sh in wb.sheetnames:
                        ws = wb[sh]
                        # max_row inclui header
                        n = max(0, (ws.max_row or 1) - 1)
                        contagens.append(f"{sh}: {n}")
                wb.close()
                if contagens:
                    ctk.CTkLabel(card1, text="  ·  ".join(contagens),
                                 font=ctk.CTkFont(size=11),
                                 anchor="w").pack(fill="x", padx=14, pady=(0, 8))
            except Exception:
                pass
        else:
            ctk.CTkLabel(card1, text="⚠ arquivo não encontrado",
                         text_color="#fcd34d",
                         font=ctk.CTkFont(size=11)).pack(padx=14, pady=8)

        # ----- Card 2: Dump da Rede ----------
        card2 = self._dash_card(painel, "🗄 Dump", "#0891b2", row=0, col=1)
        dump_path = _caminho_dump()
        if os.path.exists(dump_path):
            info_dump = _info_arquivo(dump_path)
            data_imp = CONFIG.get("dump_ultimo_import", "—")
            ctk.CTkLabel(card2, text=f"{info_dump['tamanho']}",
                         font=ctk.CTkFont(size=12, weight="bold"),
                         anchor="w").pack(fill="x", padx=14, pady=(2, 0))
            ctk.CTkLabel(card2, text=f"importado: {data_imp}",
                         font=ctk.CTkFont(size=10), text_color="gray60",
                         anchor="w").pack(fill="x", padx=14, pady=(0, 6))
            # contagem por tech (sem ler tudo — usa parquet metadata se existir)
            linhas_tec = []
            for tec in ("3G", "4G", "5G"):
                pq = _caminho_dump_parquet(tec)
                try:
                    if os.path.exists(pq):
                        import pyarrow.parquet as _pq
                        n = _pq.ParquetFile(pq).metadata.num_rows
                        linhas_tec.append(f"{tec}: {n:,}")
                except Exception:
                    pass
            if linhas_tec:
                ctk.CTkLabel(card2, text="  ·  ".join(linhas_tec),
                             font=ctk.CTkFont(size=11),
                             anchor="w").pack(fill="x", padx=14, pady=(0, 8))
            else:
                ctk.CTkLabel(card2, text="(cache parquet ainda não gerado)",
                             font=ctk.CTkFont(size=10), text_color="gray60",
                             anchor="w").pack(fill="x", padx=14, pady=(0, 8))
        else:
            ctk.CTkLabel(card2, text="⚠ não importado ainda",
                         text_color="#fcd34d",
                         font=ctk.CTkFont(size=11)).pack(padx=14, pady=8)
            ctk.CTkButton(card2, text="Importar dump agora",
                          fg_color="#0891b2", hover_color="#0e7490",
                          command=lambda: self._executar_acao(
                              "importar_dump_rede", "Importar Dump da Rede")
                          ).pack(padx=14, pady=(0, 10))

        # ----- Card 3: Backup ----------
        card3 = self._dash_card(painel, "🛡 Backup", "#16a34a", row=0, col=2)
        backup_path = THIS_DIR / backend.BACKUP_DESTINO
        if backup_path.exists():
            info_b = _info_arquivo(str(backup_path))
            ctk.CTkLabel(card3, text=backend.BACKUP_DESTINO,
                         font=ctk.CTkFont(size=12, weight="bold"),
                         anchor="w").pack(fill="x", padx=14, pady=(2, 0))
            ctk.CTkLabel(card3, text=f"{info_b['tamanho']} · {info_b['modificado']}",
                         font=ctk.CTkFont(size=10), text_color="gray60",
                         anchor="w").pack(fill="x", padx=14, pady=(0, 6))
        else:
            ctk.CTkLabel(card3, text="⚠ sem backup",
                         text_color="#fcd34d",
                         font=ctk.CTkFont(size=11)).pack(padx=14, pady=(8, 4))
        ctk.CTkButton(card3, text="Criar backup agora", height=28,
                      fg_color="#16a34a", hover_color="#15803d",
                      command=self._criar_backup_manual
                      ).pack(padx=14, pady=(0, 10))

        # ----- Card 4: Últimas estações ----------
        card4 = self._dash_card(painel, "📍 Estações recentes", "#9333ea",
                                row=1, col=0, colspan=1)
        recentes = CONFIG.get("ultimas_estacoes", [])
        if recentes:
            for est in recentes[:6]:
                ctk.CTkLabel(card4, text=f"·  {est}",
                             font=ctk.CTkFont(size=11),
                             anchor="w").pack(fill="x", padx=14, pady=1)
        else:
            ctk.CTkLabel(card4, text="(nenhuma ainda — use Gerar Scripting)",
                         text_color="gray60", font=ctk.CTkFont(size=11)
                         ).pack(padx=14, pady=8)

        # ----- Card 5: Ações rápidas (2 colunas) ----------
        card5 = self._dash_card(painel, "⚡ Ações rápidas", "#ea580c",
                                row=1, col=1, colspan=2)
        atalhos_rapidos = [
            ("📥 Importar CGI", "importar_cgi_novo_modelo", "Importar CGI (Novo Modelo)", "#2563eb"),
            ("📡 Auto-canais", "auto_preencher_canais_pos_import", "Auto-preencher canais", "#0891b2"),
            ("⚙ Gerar Scripting", "gerar_scripting_multi", "Gerar Scripting (múltiplas)", "#9333ea"),
            ("🌐 Vizinhanças 3G", "gerar_vizinhas_multi_3g", "Gerar Vizinhas 3G", "#ea580c"),
        ]
        wrap_atalhos = ctk.CTkFrame(card5, fg_color="transparent")
        wrap_atalhos.pack(fill="x", padx=10, pady=6)
        wrap_atalhos.grid_columnconfigure((0, 1), weight=1, uniform="ata")
        for i, (label, fn, full_label, cor) in enumerate(atalhos_rapidos):
            ctk.CTkButton(
                wrap_atalhos, text=label, height=36, fg_color=cor,
                font=ctk.CTkFont(size=12, weight="bold"),
                command=lambda f=fn, l=full_label: self._executar_acao(f, l),
            ).grid(row=i // 2, column=i % 2, sticky="ew", padx=4, pady=4)

    def _dash_card(self, parent, titulo: str, cor_borda: str,
                   row: int, col: int, colspan: int = 1) -> ctk.CTkFrame:
        """Cria um card padrão do dashboard. Retorna o frame interno
        onde adicionar conteúdo."""
        wrap = ctk.CTkFrame(parent, corner_radius=12,
                            border_width=1, border_color=cor_borda)
        wrap.grid(row=row, column=col, columnspan=colspan,
                  sticky="nsew", padx=8, pady=8)
        # Header colorido
        hdr = ctk.CTkFrame(wrap, fg_color=cor_borda, corner_radius=0, height=4)
        hdr.pack(fill="x")
        ctk.CTkLabel(wrap, text=titulo,
                     font=ctk.CTkFont(size=13, weight="bold"),
                     anchor="w").pack(fill="x", padx=14, pady=(8, 2))
        return wrap

    def _popular_acoes(self, painel: ctk.CTkScrollableFrame, categoria: str):
        cor_normal, cor_hover = self.CATEGORIA_CORES[categoria]
        for i, (titulo, func_name, icone) in enumerate(self.ACOES[categoria]):
            card = ctk.CTkFrame(painel, height=110, corner_radius=12)
            card.grid(row=i // 2, column=i % 2, sticky="nsew", padx=8, pady=8)
            card.grid_columnconfigure(0, weight=1)

            ctk.CTkLabel(card, text=f"{icone}  {titulo}",
                         font=ctk.CTkFont(size=15, weight="bold"),
                         anchor="w").grid(row=0, column=0,
                                          sticky="w", padx=16, pady=(14, 4))

            descricao = self._descricao_breve(func_name)
            ctk.CTkLabel(card, text=descricao, anchor="w",
                         text_color="gray60", wraplength=420,
                         font=ctk.CTkFont(size=11)
                         ).grid(row=1, column=0, sticky="w", padx=16, pady=(0, 8))

            label_btn = self._label_botao(func_name)
            ctk.CTkButton(card, text=label_btn, width=120, height=30,
                          fg_color=cor_normal, hover_color=cor_hover,
                          font=ctk.CTkFont(size=12, weight="bold"),
                          command=lambda fn=func_name, lbl=titulo:
                              self._executar_acao(fn, lbl)
                          ).grid(row=2, column=0, sticky="e", padx=16, pady=(0, 12))

    @staticmethod
    def _label_botao(func_name: str) -> str:
        """Retorna o verbo do botão a partir do nome da função."""
        prefix_to_label = (
            ("auto_",     "Preencher"),
            ("importar_", "Importar"),
            ("exportar_", "Exportar"),
            ("gerar_",    "Gerar"),
            ("preencher_", "Gerar"),
            ("criar_",    "Criar"),
            ("remover_",  "Remover"),
        )
        for prefix, label in prefix_to_label:
            if func_name.startswith(prefix):
                return label
        return "Executar"

    def _descricao_breve(self, func_name: str) -> str:
        mapping = {
            "importar_cgi": "Carregar planilha de origem CGI no RF_Plan principal.",
            "importar_cgi_novo_modelo": "Carregar CGI seguindo o novo modelo de planilha.",
            "importar_resultado_vizinhas": "Importar resultado de vizinhanças externo.",
            "importar_resultado_vizinhas_3g": "Importar resultado específico de vizinhas 3G.",
            "importar_resultado_vizinhas_4g_5g": "Importar resultado de vizinhas 4G/5G.",
            "importar_resultado_vizinhas_4g_4g": "Importar aba LTE-LTE do export Ericsson para Resultado_Vizinhas_4G_4G.",
            "gerar_vizinhas_multi_4g_4g_por_relacoes": "Por elemento — usa Resultado_Vizinhas_4G_4G (relações importadas).",
            "importar_vizinhas_5g": "Importar vizinhas 5G_4G e 5G_5G.",
            "importar_vizinhas_5g_so_base": "Salva as bases 5G_4G e 5G_5G no arquivo. Use depois 'Gerar' por elemento.",
            "importar_dump_rede": "Importa dump (network_config_export) p/ Dump_Rede.xlsx. Faz uma vez, fica salvo.",
            "gerar_vizinhas_multi_4g_4g": "Por estação — gera 4G_4G_NEW combinando todas as células de elementos diferentes da mesma ESTACAO. Usa 4G_Scripting + aba 4G + Dump_Rede.",
            "auto_preencher_canais_pos_import": "Preenche DL/UL EARFCN, BW, FREQ BAND (4G), SSB FREQ, DL NARFCN (5G), DL/UL UARFCN (3G) baseado no Dump_Rede.",
            "exportar_cgi_single": "Exportar CGI de UMA estação (até coluna V).",
            "exportar_cgi_multiple": "Exportar CGI de várias estações (até coluna V).",
            "exportar_plano_completo_multiple": "Exportar plano completo (todas as colunas).",
            "gerar_scripting_single": "Gerar scripting para UMA estação.",
            "gerar_scripting_multi": "Gerar scripting para várias estações.",
            "preencher_template_nl": "Preencher Templates NL (2G/3G/4G/5G) — 1 estação.",
            "preencher_templates_nl_multiplas": "Preencher Templates NL para várias estações.",
            "gerar_sites_ferramenta_vizinha": "Gerar lista de sites por tecnologia.",
            "gerar_sites_ferramenta_vizinha_com_export": "Gera lista e exporta cellInfo_*.xlsx automaticamente na pasta Templates Ericsson.",
            "criar_vizinhanças": "Criar vizinhanças cruzadas.",
            "preencher_3g_3g_por_resultado_vizinhas": "Preenche 3G_3G processando TODA a aba sem filtro.",
            "gerar_vizinhas_multi_3g": "Por elemento — gera 3G_3G (IDA+VOLTA) e 3G_EXT_3G (externas, RNC diferente).",
            "preencher_4g_5g_new": "Preencher aba 4G_5G_NEW.",
            "preencher_5g_4g_new": "Preencher aba 5G_4G_NEW.",
            "preencher_5g_5g_new": "Preencher aba 5G_5G_NEW.",
            "remover_cgi": "Apaga TODAS as linhas da estação nas abas 2G, 3G, 4G e 5G.",
        }
        return mapping.get(func_name, "")

    def _construir_painel_log(self):
        self.painel_log = ctk.CTkFrame(self, height=220, corner_radius=0)
        self.painel_log.grid(row=2, column=0, columnspan=2, sticky="nsew")
        self.painel_log.grid_columnconfigure(0, weight=1)
        self.painel_log.grid_rowconfigure(1, weight=1)

        topo_log = ctk.CTkFrame(self.painel_log, fg_color="transparent")
        topo_log.grid(row=0, column=0, sticky="ew", padx=10, pady=(8, 4))

        ctk.CTkLabel(topo_log, text="Console",
                     font=ctk.CTkFont(size=13, weight="bold")
                     ).pack(side="left")

        # Filtro
        ctk.CTkLabel(topo_log, text="Filtro:",
                     font=ctk.CTkFont(size=11),
                     text_color="gray60").pack(side="left", padx=(20, 4))
        self.filtro_log = ctk.CTkOptionMenu(
            topo_log, width=120, height=24, dynamic_resizing=False,
            font=ctk.CTkFont(size=11),
            values=["Todos", "Sucessos", "Avisos", "Erros", "Info"],
            command=self._aplicar_filtro_log,
        )
        self.filtro_log.set("Todos")
        self.filtro_log.pack(side="left")

        ctk.CTkButton(topo_log, text="Salvar log...", width=100, height=24,
                      fg_color="gray40", hover_color="gray30",
                      font=ctk.CTkFont(size=11),
                      command=self._exportar_log).pack(side="right", padx=(4, 0))
        ctk.CTkButton(topo_log, text="Limpar", width=70, height=24,
                      fg_color="gray40", hover_color="gray30",
                      font=ctk.CTkFont(size=11),
                      command=self._limpar_log).pack(side="right")

        is_dark = ctk.get_appearance_mode() == "Dark"
        self.txt_log = tk.Text(self.painel_log, height=10, wrap="word",
                               bg="#0f1117" if is_dark else "#ffffff",
                               fg="#dcdcdc" if is_dark else "#222",
                               insertbackground="#888",
                               font=("Consolas", 10),
                               relief="flat", borderwidth=0)
        self.txt_log.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 10))

        scroll = ttk.Scrollbar(self.painel_log, command=self.txt_log.yview)
        scroll.grid(row=1, column=1, sticky="ns", pady=(0, 10), padx=(0, 6))
        self.txt_log.configure(yscrollcommand=scroll.set)

        self.txt_log.tag_configure("info", foreground="#7dd3fc")
        self.txt_log.tag_configure("ok", foreground="#86efac")
        self.txt_log.tag_configure("warn", foreground="#fcd34d")
        self.txt_log.tag_configure("erro", foreground="#fca5a5")
        self.txt_log.tag_configure("muted", foreground="#94a3b8")
        self.txt_log.tag_configure("default",
                                   foreground="#dcdcdc" if is_dark else "#222")

    def _construir_status_bar(self):
        self.status = ctk.CTkLabel(self, text="Pronto", anchor="w",
                                   text_color="gray60",
                                   font=ctk.CTkFont(size=11))
        self.status.grid(row=3, column=0, columnspan=2, sticky="ew",
                         padx=14, pady=(0, 6))

    # ---------------- Toolbar / status do arquivo ---------------------------
    def _atualizar_status_arquivo(self):
        destino = THIS_DIR / backend.ARQUIVO_DESTINO
        backup = THIS_DIR / backend.BACKUP_DESTINO
        info_d = _info_arquivo(str(destino))
        info_b = _info_arquivo(str(backup))

        if info_d["existe"]:
            txt = (f"📄 {backend.ARQUIVO_DESTINO}  "
                   f"·  {info_d['tamanho']}  ·  mod. {info_d['modificado']}")
            if info_b["existe"]:
                txt += f"   |   🛡 backup: {info_b['modificado']}"
            else:
                txt += "   |   🛡 sem backup"
        else:
            txt = f"⚠ {backend.ARQUIVO_DESTINO} não encontrado em {THIS_DIR}"
        try:
            self.lbl_status_arquivo.configure(text=txt)
        except Exception:
            pass

    def _abrir_destino(self):
        destino = THIS_DIR / backend.ARQUIVO_DESTINO
        if not destino.exists():
            messagebox.showwarning(
                "Arquivo não encontrado",
                f"{backend.ARQUIVO_DESTINO} não está em:\n{THIS_DIR}"
            )
            return
        _abrir_no_explorer(str(destino))
        self._log(f"📂 Abrindo {destino.name} no Excel…\n", "muted")
        logger.info("Abrir destino: %s", destino)

    def _criar_backup_manual(self):
        try:
            ok = backend.criar_backup_sobrescrever()
            if ok:
                self._log("🛡 Backup criado/sobrescrito com sucesso.\n", "ok")
                logger.info("Backup manual criado")
            else:
                self._log("⚠ Não foi possível criar o backup (arquivo destino não existe?).\n",
                          "warn")
            self._atualizar_status_arquivo()
        except Exception as e:
            self._log(f"❌ Erro ao criar backup: {e}\n", "erro")
            logger.exception("Erro ao criar backup")

    # ---------------- Ações de UI -------------------------------------------
    def _selecionar_categoria(self, cat: str):
        if cat not in self.ACOES:
            return
        self.categoria_atual = cat
        self.lbl_categoria.configure(text=cat)

        # Limpa o painel e renderiza conteúdo da categoria
        for w in self.painel_acoes.winfo_children():
            w.destroy()
        if cat == "Início":
            self._construir_dashboard(self.painel_acoes)
        else:
            self._popular_acoes(self.painel_acoes, cat)

        # Highlight do botão da sidebar
        for nome, btn in self.botoes_categoria.items():
            if nome == cat:
                btn.configure(fg_color=("gray80", "gray30"))
            else:
                btn.configure(fg_color="transparent")

    def _toggle_tema(self):
        novo = "dark" if self.switch_tema.get() else "light"
        ctk.set_appearance_mode(novo)
        CONFIG["tema"] = novo
        salvar_config(CONFIG)
        if novo == "dark":
            self.txt_log.configure(bg="#0f1117", fg="#dcdcdc")
        else:
            self.txt_log.configure(bg="#ffffff", fg="#222")

    def _limpar_log(self):
        self.txt_log.configure(state="normal")
        self.txt_log.delete("1.0", "end")

    def _aplicar_filtro_log(self, valor: str):
        """Esconde linhas que não correspondem ao filtro selecionado.
        Implementação simples: mostra TUDO, mas apenas as linhas com a tag
        certa ficam visíveis. As demais ficam com cor de fundo do bg
        (efetivamente invisíveis). Não persistente — reaparece ao limpar.
        """
        tags_mostrar = {
            "Todos":    {"info", "ok", "warn", "erro", "muted", "default"},
            "Sucessos": {"ok"},
            "Avisos":   {"warn"},
            "Erros":    {"erro"},
            "Info":     {"info", "muted"},
        }.get(valor, {"info", "ok", "warn", "erro", "muted", "default"})

        is_dark = ctk.get_appearance_mode() == "Dark"
        bg = "#0f1117" if is_dark else "#ffffff"
        cores = {
            "info":    "#7dd3fc",
            "ok":      "#86efac",
            "warn":    "#fcd34d",
            "erro":    "#fca5a5",
            "muted":   "#94a3b8",
            "default": "#dcdcdc" if is_dark else "#222",
        }
        for tag, cor in cores.items():
            if tag in tags_mostrar:
                self.txt_log.tag_configure(tag, foreground=cor, elide=False)
            else:
                # esconde efetivamente: elide=True faz o tkinter ocultar
                self.txt_log.tag_configure(tag, foreground=cor, elide=True)

    def _exportar_log(self):
        """Salva o conteúdo do console em rf_plan_gui_log_AAAA-MM-DD.txt."""
        try:
            nome = f"rf_plan_log_{datetime.now().strftime('%Y-%m-%d_%H%M%S')}.txt"
            caminho = filedialog.asksaveasfilename(
                title="Salvar log como…",
                initialfile=nome,
                defaultextension=".txt",
                filetypes=[("Texto", "*.txt"), ("Todos", "*.*")],
                parent=self,
            )
            if not caminho:
                return
            with open(caminho, "w", encoding="utf-8") as f:
                f.write(self.txt_log.get("1.0", "end"))
            self._log(f"💾 Log salvo: {caminho}\n", "ok")
            _abrir_no_explorer(os.path.dirname(caminho))
        except Exception as e:
            self._log(f"❌ Erro ao salvar log: {e}\n", "erro")

    def _registrar_atalhos(self):
        cats = list(self.ACOES.keys())
        for i, cat in enumerate(cats[:5], start=1):
            self.bind_all(f"<Control-Key-{i}>",
                          lambda e, c=cat: self._selecionar_categoria(c))
        self.bind_all("<Control-b>", lambda e: self._criar_backup_manual())
        self.bind_all("<Control-B>", lambda e: self._criar_backup_manual())
        self.bind_all("<F5>", lambda e: self._atualizar_status_arquivo())
        self.bind_all("<F1>", lambda e: self._mostrar_ajuda())
        self.bind_all("<Control-q>", lambda e: self._sair())
        self.bind_all("<Control-Q>", lambda e: self._sair())

    def _tick_status(self):
        if not self.executando:
            self._atualizar_status_arquivo()
        self.after(5000, self._tick_status)

    def _mostrar_ajuda(self):
        """Diálogo com todos os atalhos de teclado e instruções rápidas."""
        dlg = ctk.CTkToplevel(self)
        dlg.title("Ajuda — RF Plan CGI")
        dlg.geometry("620x560")
        dlg.transient(self)
        dlg.grab_set()
        try:
            x = self.winfo_x() + (self.winfo_width() // 2) - 310
            y = self.winfo_y() + (self.winfo_height() // 2) - 280
            dlg.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        except Exception:
            pass

        ctk.CTkLabel(dlg, text="RF Plan CGI — Painel de Controle",
                     font=ctk.CTkFont(size=17, weight="bold")
                     ).pack(pady=(18, 2))
        ctk.CTkLabel(dlg, text="Atalhos e dicas de uso",
                     font=ctk.CTkFont(size=11),
                     text_color="gray60").pack(pady=(0, 14))

        scroll = ctk.CTkScrollableFrame(dlg, width=560)
        scroll.pack(padx=20, pady=(0, 10), fill="both", expand=True)

        def _secao(titulo: str):
            ctk.CTkLabel(scroll, text=titulo,
                         font=ctk.CTkFont(size=13, weight="bold"),
                         anchor="w").pack(fill="x", pady=(10, 4))

        def _atalho(tecla: str, descricao: str):
            row = ctk.CTkFrame(scroll, fg_color="transparent")
            row.pack(fill="x", pady=2)
            ctk.CTkLabel(row, text=tecla, width=140, anchor="w",
                         font=ctk.CTkFont(size=12, weight="bold"),
                         text_color="#7dd3fc").pack(side="left", padx=(8, 8))
            ctk.CTkLabel(row, text=descricao, anchor="w",
                         font=ctk.CTkFont(size=12)).pack(side="left")

        _secao("⌨ Atalhos de teclado")
        _atalho("Ctrl + 1..6",   "Trocar de categoria (Início, Importar, …)")
        _atalho("Ctrl + B",      "Criar backup do RF_Plan_CGI agora")
        _atalho("F5",            "Atualizar status do arquivo no topo")
        _atalho("F1",            "Abrir esta janela de ajuda")
        _atalho("Ctrl + Q",      "Sair (pergunta se houver operação em curso)")

        _secao("🔄 Fluxo recomendado")
        ctk.CTkLabel(scroll, anchor="w", justify="left", wraplength=520,
                     text=(
                         "1. (1ª vez) Importar Dump da Rede — fica salvo em "
                         "Dump_Rede.xlsx + cache parquet.\n"
                         "2. Importar CGI (Novo Modelo).\n"
                         "3. Auto-preencher canais (a partir do Dump) — "
                         "preenche EARFCN/UARFCN/SSB/BW/freqBand vazios.\n"
                         "4. Gerar Scripting (1 ou múltiplas estações).\n"
                         "5. Templates NL conforme necessidade.\n"
                         "6. Importar Resultado_Vizinhas / Vizinhas 3G/4G_5G/5G.\n"
                         "7. Gerar Vizinhanças por elemento ou estação."
                     ),
                     font=ctk.CTkFont(size=12)
                     ).pack(fill="x", padx=8, pady=(0, 4))

        _secao("🗂 Arquivos importantes (na pasta do programa)")
        for path_label, descricao in [
            ("RF_Plan_CGI.xlsx",        "Fonte da verdade — abas 2G/3G/4G/5G, Scripting, Vizinhas etc."),
            ("RF_Plan_CGI_backup.xlsx", "Último backup automático/manual"),
            ("Dump_Rede.xlsx",          "Dump da rede importado (3G + 4G + 5G + Bandas_*)"),
            ("cache/dump_*.parquet",    "Cache binário do dump (50× mais rápido pra buscar)"),
            ("rf_plan_gui.log",         "Auditoria — log de todas as execuções com timestamp"),
            ("logo_ng.png / logo_claro.png", "Logos opcionais — coloque pra aparecer na sidebar"),
        ]:
            row = ctk.CTkFrame(scroll, fg_color="transparent")
            row.pack(fill="x", pady=2)
            ctk.CTkLabel(row, text=path_label, width=200, anchor="w",
                         font=ctk.CTkFont(size=11, weight="bold"),
                         text_color="#86efac").pack(side="left", padx=(8, 8))
            ctk.CTkLabel(row, text=descricao, anchor="w", wraplength=320,
                         font=ctk.CTkFont(size=11)).pack(side="left")

        _secao("💡 Dicas")
        for dica in [
            "• Arraste um .xlsx pra janela: abre pré-visualização das abas e linhas.",
            "• O diálogo de Elemento tem busca — digite parte do nome (ex: SICPV) pra filtrar.",
            "• Em 'múltiplos elementos' a ORDEM importa: relações sairão na ordem que você adicionou.",
            "• Console na parte de baixo: filtro Erros/Avisos/Sucessos + botão Salvar log.",
            "• Auto-canais NÃO sobrescreve valores já preenchidos — engenheiro de RF tem prioridade.",
        ]:
            ctk.CTkLabel(scroll, text=dica, anchor="w", wraplength=520,
                         font=ctk.CTkFont(size=11)
                         ).pack(fill="x", padx=8, pady=1)

        ctk.CTkButton(dlg, text="Fechar", width=120, command=dlg.destroy
                      ).pack(pady=(4, 14))

    def _sair(self):
        if self.executando:
            confirma = messagebox.askyesno(
                "Sair",
                "Há uma operação em andamento.\n\n"
                "Deseja realmente sair? A operação será interrompida.",
            )
            if not confirma:
                return
        logger.info("=== Painel encerrado pelo usuário ===")
        try:
            self.destroy()
        except Exception:
            pass
        # garante que processos filhos terminem
        try:
            os._exit(0)
        except Exception:
            sys.exit(0)

    def _set_status(self, texto: str):
        try:
            self.status.configure(text=texto)
        except Exception:
            pass

    # ---------------- Drag & drop -------------------------------------------
    def _on_drop_arquivo(self, event):
        if not HAS_DND:
            return
        bruto = event.data or ""
        caminhos = self._parse_dnd_paths(bruto)
        if not caminhos:
            return
        primeiro = caminhos[0]
        self._log(f"\n📂 Arquivo recebido (drag & drop): {primeiro}\n", "info")

        if not primeiro.lower().endswith((".xlsx", ".xlsm", ".xlsb", ".xls")):
            self._log("Arquivo ignorado: não é Excel.\n", "warn")
            return

        CONFIG["ultima_pasta_origem"] = os.path.dirname(primeiro)
        salvar_config(CONFIG)

        dlg = DialogoPreVisualizacao(self, primeiro)
        if dlg.confirmado:
            self._log("Pré-visualização confirmada. Selecione a ação Importar correspondente "
                      "no painel — quando o programa pedir o arquivo, basta clicar em Abrir.\n",
                      "muted")
            self._set_status(f"Arquivo pronto: {os.path.basename(primeiro)}")
        else:
            self._log("Pré-visualização cancelada.\n", "warn")

    def _parse_dnd_paths(self, bruto: str) -> List[str]:
        out, atual, dentro_chave = [], "", False
        for ch in bruto:
            if ch == "{":
                dentro_chave = True
            elif ch == "}":
                dentro_chave = False
                if atual:
                    out.append(atual)
                    atual = ""
            elif ch == " " and not dentro_chave:
                if atual:
                    out.append(atual)
                    atual = ""
            else:
                atual += ch
        if atual:
            out.append(atual)
        return [p for p in out if p]

    # ---------------- Log thread-safe ---------------------------------------
    def _processar_fila(self):
        try:
            while True:
                tipo, dado = self.fila_log.get_nowait()
                if tipo == "log":
                    self._append_log(dado)
                elif tipo == "status":
                    self._set_status(dado)
                    self.barra_progresso.configure(mode="indeterminate")
                    self.barra_progresso.start()
                elif tipo == "progress_stop":
                    self.barra_progresso.stop()
                    self.barra_progresso.configure(mode="determinate")
                    self.barra_progresso.set(0)
        except queue.Empty:
            pass
        self.after(80, self._processar_fila)

    def _append_log(self, texto: str):
        tag = "default"
        baixo = texto.strip()
        if not baixo:
            self.txt_log.insert("end", texto, tag)
            self.txt_log.see("end")
            return
        if any(p in baixo for p in ("✅", "Backup criado", "concluído", "criada", "criado")):
            tag = "ok"
        elif any(p in baixo for p in ("⚠️", "atenção", "Atenção", "WARNING")):
            tag = "warn"
        elif any(p in baixo for p in ("❌", "Erro", "ERRO", "Traceback", "Exception")):
            tag = "erro"
        elif baixo.startswith("ℹ") or "info" in baixo.lower()[:20]:
            tag = "info"
        self.txt_log.insert("end", texto, tag)
        self.txt_log.see("end")
        try:
            msg = texto.rstrip("\n")
            if msg:
                logger.info(msg)
        except Exception:
            pass

    def _log(self, texto: str, tag: str = "default"):
        self.txt_log.insert("end", texto, tag)
        self.txt_log.see("end")

    def _patch_builtins(self):
        gui = self
        original_input = builtins.input
        def gui_input(prompt: str = "") -> str:
            if threading.current_thread() is threading.main_thread():
                return resp or ""
            gui.input_resposta = None
            gui.input_evento.clear()
            def pedir():
                gui.input_resposta = gui._abrir_dialogo_input(prompt)
                gui.input_evento.set()
            gui.after(0, pedir)
            gui.input_evento.wait()
            return gui.input_resposta or ""
        builtins.input = gui_input
        self._original_input = original_input
        self._stdout_orig = sys.stdout if sys.stdout is not None else None
        self._stderr_orig = sys.stderr if sys.stderr is not None else None
        sys.stdout = StdoutRedirector(self.fila_log, self._stdout_orig)
        sys.stderr = StdoutRedirector(self.fila_log, self._stderr_orig)

    def _listar_estacoes_disponiveis(self) -> List[str]:
        """Coleta TODAS as estações únicas de várias fontes:
           - Abas 2G/3G/4G/5G do RF_Plan_CGI (coluna ESTACAO)
           - 4G_Scripting (ESTACAO)
           - Dump_Rede 3G/4G/5G (coluna Estação)
        Cache em memória — recalcula a cada chamada (rápido).
        """
        import pandas as _pd
        estacoes: set = set()

        # 1) RF_Plan abas principais + scripting
        destino = THIS_DIR / backend.ARQUIVO_DESTINO
        if destino.exists():
            for aba in ("2G", "3G", "4G", "5G",
                        "2G_Scripting", "3G_Scripting", "4G_Scripting", "5G_Scripting"):
                try:
                    df = _pd.read_excel(destino, sheet_name=aba, dtype=str)
                except Exception:
                    continue
                if df is None or df.empty:
                    continue
                for c in df.columns:
                    if str(c).strip().upper() in ("ESTACAO", "ESTAÇÃO"):
                        for v in df[c].dropna().astype(str):
                            v = v.strip()
                            if v:
                                estacoes.add(v)
                        break

        # 2) Dump_Rede (mais rápido via parquet)
        for tec in ("3G", "4G", "5G"):
            try:
                df = _carregar_dump(tec)
            except Exception:
                continue
            if df is None or df.empty:
                continue
            for c in df.columns:
                if str(c).strip().lower() in ("estação", "estacao"):
                    for v in df[c].dropna().astype(str):
                        v = v.strip()
                        if v:
                            estacoes.add(v)
                    break

        return sorted(estacoes)

    def _listar_elementos_para_acao(self) -> List[str]:
        sheet = self.ELEMENTO_SHEET_MAP.get(self.acao_em_execucao or "")
        if not sheet:
            return []
        destino = THIS_DIR / backend.ARQUIVO_DESTINO
        if not destino.exists() or load_workbook is None:
            return []
        try:
            import pandas as pd
            df = pd.read_excel(destino, sheet_name=sheet, dtype=str)
        except Exception:
            return []
        if df is None or df.empty:
            return []
        col = None
        for c in df.columns:
            if str(c).strip().lower() == "source.ne_name":
                col = c
                break
        if col is None and len(df.columns) > 0:
            col = df.columns[0]
        if col is None:
            return []
        try:
            import pandas as _pd
            valores = (
                df[col].dropna().astype(str).str.strip()
                .replace("", _pd.NA).dropna().unique().tolist()
            )
        except Exception:
            valores = list({str(v).strip() for v in df[col].tolist() if str(v).strip()})
        return sorted(set(str(v) for v in valores if str(v).strip()))

    def _patch_escolher_arquivo(self):
        gui = self
        # 1) Patch backend.escolher_arquivo_entrada
        original = backend.escolher_arquivo_entrada
        def wrap_escolher(*a, **kw):
            path = original(*a, **kw)
            if path:
                gui.ultimo_arquivo_entrada = path
            return path
        backend.escolher_arquivo_entrada = wrap_escolher

        # 2) Patch filedialog.askopenfilename direto (algumas funções do
        # backend chamam ele direto, sem passar por escolher_arquivo_entrada)
        try:
            orig_ask = filedialog.askopenfilename
            def wrap_ask(*a, **kw):
                path = orig_ask(*a, **kw)
                if path:
                    gui.ultimo_arquivo_entrada = path
                return path
            filedialog.askopenfilename = wrap_ask
        except Exception:
            pass

    def _abrir_dialogo_input(self, prompt: str) -> str:
        prompt_lower = prompt.lower()
        sugestoes = CONFIG.get("ultimas_estacoes", [])
        multilinha = "separadas por vírgula" in prompt_lower or "separados por vírgula" in prompt_lower
        if "número da aba" in prompt_lower or "número" in prompt_lower:
            sheets: List[str] = []
            arq = self.ultimo_arquivo_entrada
            if arq and os.path.exists(arq) and load_workbook is not None:
                try:
                    wb = load_workbook(arq, read_only=True)
                    sheets = list(wb.sheetnames)
                    wb.close()
                except Exception:
                    sheets = []
            if sheets:
                dlg = DialogoSelecionarAba(self, prompt.strip(), sheets)
                return dlg.resultado_indice or ""
            dlg = DialogoEntradaTexto(self, "Selecionar aba", prompt.strip(),
                                      placeholder="Ex: 1")
            return dlg.resultado or ""
        if "elementos" in prompt_lower and ("vírgula" in prompt_lower or "virgula" in prompt_lower):
            elementos = self._listar_elementos_para_acao()
            if elementos:
                dlg = DialogoSelecionarMultiElementos(self, prompt.strip(), elementos)
                if dlg.resultado:
                    return ",".join(dlg.resultado)
                return ""
        if "elemento" in prompt_lower:
            elementos = self._listar_elementos_para_acao()
            if elementos:
                dlg = DialogoSelecionarElemento(self, prompt.strip(), elementos)
                return dlg.resultado or ""

        # ESTAÇÕES (múltiplas, separadas por vírgula) — usa lista pesquisável
        # com chips. Aceita também "*" pra todas (caso do auto-canais).
        if ("estaç" in prompt_lower
                and ("vírgula" in prompt_lower or "virgula" in prompt_lower)):
            estacoes_disp = self._listar_estacoes_disponiveis()
            if estacoes_disp:
                dlg = DialogoSelecionarMultiElementos(
                    self, prompt.strip(), estacoes_disp)
                if dlg.resultado:
                    valor = ",".join(dlg.resultado)
                    # alimenta a lista de Recentes
                    for est in dlg.resultado:
                        if est not in sugestoes:
                            sugestoes.insert(0, est)
                    CONFIG["ultimas_estacoes"] = sugestoes[:8]
                    salvar_config(CONFIG)
                    return valor
                return ""

        # ESTAÇÃO (uma só) — lista pesquisável simples
        if "estaç" in prompt_lower:
            estacoes_disp = self._listar_estacoes_disponiveis()
            if estacoes_disp:
                dlg = DialogoSelecionarElemento(self, prompt.strip(), estacoes_disp)
                valor = dlg.resultado or ""
                if valor and valor not in sugestoes:
                    sugestoes.insert(0, valor)
                    CONFIG["ultimas_estacoes"] = sugestoes[:8]
                    salvar_config(CONFIG)
                return valor
        titulo = "Entrada"
        if "estação" in prompt_lower or "estações" in prompt_lower:
            titulo = "Estação(ões)"
        elif "elemento" in prompt_lower:
            titulo = "Elemento (source.ne_name)"
        dlg = DialogoEntradaTexto(self, titulo, prompt.strip(),
                                  placeholder="Digite aqui...",
                                  multilinha=multilinha,
                                  sugestoes=sugestoes if "estaç" in prompt_lower else None)
        valor = dlg.resultado or ""
        if "estaç" in prompt_lower and valor:
            for est in [e.strip() for e in valor.split(",") if e.strip()]:
                if est not in sugestoes:
                    sugestoes.insert(0, est)
            CONFIG["ultimas_estacoes"] = sugestoes[:8]
            salvar_config(CONFIG)
        return valor

    def _executar_acao(self, func_name: str, label: str):
        if self.executando:
            messagebox.showwarning("Em execução",
                                   "Já há uma operação em andamento. Aguarde.")
            return
        target = globals().get(func_name) or getattr(backend, func_name, None)
        if not callable(target):
            self._log(f"❌ Função '{func_name}' não encontrada.\n", "erro")
            return
        self.executando = True
        self.acao_em_execucao = func_name
        self._set_status(f"Executando: {label}…")
        self.fila_log.put(("progress_start", None))
        self._log(f"\n▶ {label}\n", "info")
        self._log("─" * 60 + "\n", "muted")
        logger.info("Iniciando ação: %s (%s)", label, func_name)
        def alvo():
            try:
                target()
                self.fila_log.put(("log", f"\n✔ {label} — concluído.\n"))
                logger.info("Ação concluída: %s", label)
            except SystemExit:
                pass
            except Exception:
                tb = traceback.format_exc()
                self.fila_log.put(("log", "\n❌ Erro durante a execução:\n"))
                self.fila_log.put(("log", tb))
                logger.error("Erro em %s:\n%s", label, tb)
            finally:
                self.fila_log.put(("progress_stop", None))
                self.fila_log.put(("status", "Pronto"))
                self.executando = False
                self.acao_em_execucao = None
                self.after(200, self._atualizar_status_arquivo)
                if self.categoria_atual == "Início":
                    self.after(300, lambda: self._selecionar_categoria("Início"))
        self.thread_atual = threading.Thread(target=alvo, daemon=True)
        self.thread_atual.start()


def _patch_filedialogs():
    askopen_orig = filedialog.askopenfilename
    asksave_orig = filedialog.asksaveasfilename
    def askopen_wrap(*a, **kw):
        if "initialdir" not in kw or not kw.get("initialdir"):
            ult = CONFIG.get("ultima_pasta_origem", "")
            if ult and os.path.isdir(ult):
                kw["initialdir"] = ult
        try:
            kw.setdefault("parent", tk._default_root)
        except Exception:
            pass
        path = askopen_orig(*a, **kw)
        if path:
            CONFIG["ultima_pasta_origem"] = os.path.dirname(path)
            salvar_config(CONFIG)
        return path
    def asksave_wrap(*a, **kw):
        if "initialdir" not in kw or not kw.get("initialdir"):
            ult = CONFIG.get("ultima_pasta_destino", "")
            if ult and os.path.isdir(ult):
                kw["initialdir"] = ult
        try:
            kw.setdefault("parent", tk._default_root)
        except Exception:
            pass
        path = asksave_orig(*a, **kw)
        if path:
            CONFIG["ultima_pasta_destino"] = os.path.dirname(path)
            salvar_config(CONFIG)
        return path
    filedialog.askopenfilename = askopen_wrap
    filedialog.asksaveasfilename = asksave_wrap


def main():
    _patch_filedialogs()
    try:
        app = RFPlanGUI()
        app.mainloop()
    except KeyboardInterrupt:
        pass
    except Exception:
        import traceback as _tb
        err_path = THIS_DIR / "rf_plan_gui_error.log"
        try:
            with open(err_path, "w", encoding="utf-8") as f:
                f.write(_tb.format_exc())
        except Exception:
            pass
        try:
            import tkinter.messagebox as _mb
            _mb.showerror("Erro fatal",
                          "O programa encontrou um erro ao iniciar.\n"
                          f"Detalhes em:\n{err_path}")
        except Exception:
            pass
        raise


if __name__ == "__main__":
    main()
