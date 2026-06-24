#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
atualizar_rf_plan.py
Versão consolidada com ajustes solicitados:
- Export CGI até coluna V (A..V)
- Forçar coluna K vazia no export
- Templates_NL preenchimento (2G,3G,4G/5G) com mapeamentos e valores fixos
- Gerar scripting single/multi mantendo o que já funcionava
- Backup sobrescreve apenas um backup: RF_Plan_CGI_backup.xlsx
- Janela de abrir/salvar em primeiro plano
- Preservação de cabeçalho/layout (escrever apenas valores)
Requirements: pandas, openpyxl, tkinter
"""

import os
import shutil
import unicodedata
import re
from datetime import datetime
from typing import Optional, Any, List, Dict

import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet
import tkinter as tk
from tkinter import filedialog

import os, shutil, pandas as pd, unicodedata, re
from openpyxl import load_workbook
import tkinter as tk
from tkinter import filedialog



# ----------------------------
# Configuração / constantes
# ----------------------------
ARQUIVO_DESTINO = "RF_Plan_CGI.xlsx"
BACKUP_DESTINO = "RF_Plan_CGI_backup.xlsx"
ABAS_PRINCIPAIS = ["2G", "3G", "4G", "5G"]
ABAS_SCRIPTING = {"3G": "3G_Scripting", "4G": "4G_Scripting", "5G": "5G_Scripting"}
TEMPLATE_NL_SHEETS = {"2G": "Template_NL_2G", "3G": "Template_NL_3G", "4G5G": "Template_NL_4G_5G"}
MAX_COL_EXPORT_V = 22  # columns A..V -> 22 columns
COLUMN_K_INDEX = 11  # 1-based index for column K
ARQUIVO_DESTINO = "RF_Plan_CGI.xlsx"
ARQUIVO_TEMP = "RF_Plan_CGI_temp.xlsx"
BACKUP_DESTINO = "RF_Plan_CGI_backup.xlsx"


# ----------------------------
# Utilitários
# ----------------------------


def _make_tk_front():
    root = tk.Tk()
    root.withdraw()
    try:
        # try to bring to front
        root.attributes('-topmost', True)
        root.update()
    except Exception:
        pass
    return root


def escolher_arquivo_entrada(title: str = "Selecione o arquivo ORIGEM (Solicitação CGI)") -> Optional[str]:
    root = _make_tk_front()
    try:
        path = filedialog.askopenfilename(title=title, filetypes=[("Excel files", "*.xlsx *.xlsm *.xlsb *.xls")])
    finally:
        try:
            root.destroy()
        except Exception:
            pass
    return path if path else None


def escolher_local_salvar(suggest_name: str = "saida.xlsx") -> Optional[str]:
    root = _make_tk_front()
    try:
        path = filedialog.asksaveasfilename(title="Salvar arquivo como...", defaultextension=".xlsx", initialfile=suggest_name,
                                            filetypes=[("Excel files", "*.xlsx")])
    finally:
        try:
            root.destroy()
        except Exception:
            pass
    return path if path else None


def normalizar_coluna(col: Optional[Any]) -> str:
    if col is None:
        return ""
    s = str(col).strip().upper()
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    s = re.sub(r"\s+", " ", s)
    s = s.replace(" ", "_")
    return s


def criar_backup_sobrescrever():
    """Cria/atualiza um backup único (sobrescreve BACKUP_DESTINO)."""
    try:
        if os.path.exists(ARQUIVO_DESTINO):
            if os.path.exists(BACKUP_DESTINO):
                # sobrescrever existente
                try:
                    os.remove(BACKUP_DESTINO)
                except Exception:
                    pass
            shutil.copy2(ARQUIVO_DESTINO, BACKUP_DESTINO)
            print(f"🛡️ Backup criado/sobrescrito: {BACKUP_DESTINO}")
            return True
        else:
            print("ℹ️ Arquivo destino não encontrado para backup.")
            return False
    except Exception as e:
        print(f"⚠️ Erro ao criar backup: {e}")
        return False


def listar_abas_xlsx(filepath: str) -> List[str]:
    try:
        wb = load_workbook(filepath, read_only=True)
        return wb.sheetnames
    except Exception:
        return []


def detectar_cabecalho_origem(filepath: str, sheet_name: str, nrows: int = 80) -> Optional[int]:
    """Tenta localizar a linha do cabeçalho na origem procurando ESTACAO / ESTAÇÃO."""
    try:
        preview = pd.read_excel(filepath, sheet_name=sheet_name, header=None, nrows=nrows, engine="openpyxl", dtype=str)
    except Exception:
        try:
            preview = pd.read_excel(filepath, sheet_name=sheet_name, header=None, nrows=nrows, dtype=str)
        except Exception:
            return None
    for i, row in preview.iterrows():
        vals = [normalizar_coluna(x) for x in row.astype(str).fillna("").values]
        if "ESTACAO" in vals or "ESTAÇÃO" in vals:
            return i
    return None


def _ler_sheet_df_safe(path: str, sheet: str) -> pd.DataFrame:
    """Leitura robusta de uma aba (pandas/openpyxl fallback). Retorna DataFrame com strings."""
    try:
        df = pd.read_excel(path, sheet_name=sheet, header=0, engine="openpyxl", dtype=str)
        if isinstance(df, dict):
            return pd.DataFrame()
        return df.fillna("")
    except Exception:
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
            if sheet not in wb.sheetnames:
                return pd.DataFrame()
            ws = wb[sheet]
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                return pd.DataFrame()
            header = [c if c is not None else "" for c in rows[0]]
            data = []
            for r in rows[1:]:
                rowvals = list(r)[:len(header)]
                while len(rowvals) < len(header):
                    rowvals.append(None)
                data.append(rowvals)
            df = pd.DataFrame(data, columns=[str(h) for h in header])
            return df.fillna("")
        except Exception:
            return pd.DataFrame()


def _sanitize_header_list(header_vals: List[Any], ensure_length: int = MAX_COL_EXPORT_V) -> List[str]:
    """Normalize header values: replace 'Unnamed' with '' and ensure length at least ensure_length."""
    if header_vals is None:
        header_vals = []
    if isinstance(header_vals, str):
        header_vals = [header_vals]
    header_clean = []
    for h in header_vals:
        if h is None:
            header_clean.append("")
        else:
            if isinstance(h, str) and h.strip().lower().startswith("unnamed"):
                header_clean.append("")
            else:
                header_clean.append(h)
    # ensure at least ensure_length items
    while len(header_clean) < ensure_length:
        header_clean.append("")
    # force column K blank (index 10 zero-based)
    if len(header_clean) >= COLUMN_K_INDEX:
        header_clean[COLUMN_K_INDEX - 1] = ""
    return header_clean[:ensure_length]


def _limpar_aba_preservar_header(ws: Worksheet):
    """Limpa valores abaixo da primeira linha; preserva cabeçalho e estilos."""
    try:
        if ws.max_row >= 2:
            ws.delete_rows(2, ws.max_row - 1)
    except Exception:
        try:
            # fallback: clear a grande região
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ws.max_column):
                for cell in row:
                    cell.value = None
        except Exception:
            pass
def normalizar_coluna(c):
    if c is None: return ""
    s = str(c).strip().upper()
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = re.sub(r"\s+", "_", s)
    return s

def escolher_arquivo_entrada(title="Selecione o arquivo de origem"):
    root = tk.Tk(); root.withdraw()
    path = filedialog.askopenfilename(title=title, filetypes=[("Excel files","*.xlsx *.xls")])
    root.destroy()
    return path

def criar_backup():
    import shutil, os
    try:
        if os.path.exists(ARQUIVO_DESTINO):
            if os.path.exists(BACKUP_DESTINO):
                os.remove(BACKUP_DESTINO)
            try:
                shutil.copy2(ARQUIVO_DESTINO, BACKUP_DESTINO)
                print(f"🛡️ Backup criado: {BACKUP_DESTINO}")
            except PermissionError:
                # Excel pode estar bloqueando o arquivo; faz uma leitura binária e copia o conteúdo
                with open(ARQUIVO_DESTINO, "rb") as src, open(BACKUP_DESTINO, "wb") as dst:
                    dst.write(src.read())
                print(f"🟡 Backup parcial criado (arquivo destino aberto): {BACKUP_DESTINO}")
    except Exception as e:
        print(f"⚠️ Falha ao criar backup: {e}")

def _ler_df(path, aba):
    try:
        df = pd.read_excel(path, sheet_name=aba, dtype=str)
        return df.fillna("")
    except Exception:
        return pd.DataFrame()

def _limpar_aba_preservar_header(ws):
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row)


# ----------------------------
# IMPORT (um arquivo por vez) - sobrescreve estações antigas quando mesmo nome
# ----------------------------


def importar_cgi():
    print("\n=== IMPORTAR CGI ===")
    origem = escolher_arquivo_entrada()
    if not origem:
        print("⚠️ Nenhum arquivo selecionado.")
        return

    # backup sobrescrever único
    criar_backup_sobrescrever()

    # verificar abas comuns
    try:
        abas_dest = listar_abas_xlsx(ARQUIVO_DESTINO)
    except Exception:
        print("⚠️ Não foi possível abrir o arquivo destino para verificar abas.")
        return
    try:
        abas_origem = listar_abas_xlsx(origem)
    except Exception:
        # fallback: tentar leitor pandas (pode falhar)
        try:
            xl = pd.ExcelFile(origem)
            abas_origem = xl.sheet_names
        except Exception:
            abas_origem = []

    abas_comuns = [a for a in ABAS_PRINCIPAIS if a in abas_dest and a in abas_origem]
    if not abas_comuns:
        print("⚠️ Nenhuma aba comum encontrada entre origem e destino.")
        return

    try:
        wb_dest = load_workbook(ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro ao abrir arquivo destino: {e}")
        return

    for aba in abas_comuns:
        print(f"\nProcessando aba: {aba}")
        try:
            # detectar cabeçalho na origem
            header_idx = detectar_cabecalho_origem(origem, aba)
            if header_idx is not None:
                try:
                    df_origem = pd.read_excel(origem, sheet_name=aba, header=header_idx, engine="openpyxl", dtype=str)
                except Exception:
                    df_origem = _ler_sheet_df_safe(origem, aba)
            else:
                df_origem = _ler_sheet_df_safe(origem, aba)
            if df_origem is None or df_origem.empty:
                print(f"⚠️ Aba {aba}: sem dados na origem. Pulando.")
                continue
            # normalize origin columns and create normalized columns as duplicates (keeps originals)
            origem_cols = list(df_origem.columns)
            for oc in origem_cols:
                n = normalizar_coluna(oc)
                if n and n not in df_origem.columns:
                    df_origem[n] = df_origem[oc].astype(str).fillna("")
            # read dest sheet as DataFrame to know dest columns
            df_dest = _ler_sheet_df_safe(ARQUIVO_DESTINO, aba)
            dest_cols = list(df_dest.columns) if not df_dest.empty else []
            # prepare aligned DataFrame with destination columns
            df_alinhado = pd.DataFrame(columns=dest_cols)
            dest_norm_map = {normalizar_coluna(c): c for c in dest_cols}
            origem_norm_map = {normalizar_coluna(c): c for c in df_origem.columns}
            # Copy matched columns
            for dest_norm, dest_real in dest_norm_map.items():
                if dest_norm in origem_norm_map:
                    df_alinhado[dest_real] = df_origem[origem_norm_map[dest_norm]]
                else:
                    # leave blank (preserve template columns)
                    df_alinhado[dest_real] = ""
            # fill missing dest columns that may not exist in template
            for c in dest_cols:
                if c not in df_alinhado.columns:
                    df_alinhado[c] = ""
            # station column check - try to determine ESTACAO in origin & dest
            est_col_orig = None
            if "ESTACAO" in origem_norm_map:
                est_col_orig = origem_norm_map["ESTACAO"]
            else:
                # fallback: H column if many columns
                if df_origem.shape[1] >= 8:
                    est_col_orig = df_origem.columns[7]
                    # add normalized alias
                    df_origem["ESTACAO"] = df_origem[est_col_orig].astype(str).fillna("")
                    est_col_orig = "ESTACAO"
            est_col_dest = None
            if "ESTACAO" in dest_norm_map:
                est_col_dest = dest_norm_map["ESTACAO"]
            else:
                # fallback to any column with 'ESTACAO' in name
                for k, v in dest_norm_map.items():
                    if "ESTACAO" in k:
                        est_col_dest = v
                        break
            if est_col_orig is None or est_col_dest is None:
                print(f"⚠️ Aba {aba}: coluna ESTACAO não encontrada na origem/destino. Pulando.")
                continue
            # determine stations in origin
            estacoes_origem = df_alinhado[est_col_dest].astype(str).fillna("").unique().tolist()
            est_norms = [normalizar_coluna(e) for e in estacoes_origem if str(e).strip() != ""]
            # filter existing destination excluding stations that appear in origin (we'll replace)
            if not df_dest.empty and est_col_dest in df_dest.columns:
                df_dest_copy = df_dest.copy()
                df_dest_copy[est_col_dest] = df_dest_copy[est_col_dest].astype(str).apply(normalizar_coluna)
                if est_norms:
                    df_dest_filtered = df_dest_copy[~df_dest_copy[est_col_dest].isin(est_norms)].copy()
                else:
                    df_dest_filtered = df_dest_copy.copy()
            else:
                df_dest_filtered = pd.DataFrame(columns=dest_cols)
            # final df
            df_final = pd.concat([df_dest_filtered, df_alinhado], ignore_index=True, sort=False)
            # WRITE: preserve header and styles — write only values from row 2 onward
            ws = wb_dest[aba]
            # clear rows below header
            _limpar_aba_preservar_header(ws)
            # compute num cols to write: preserve template columns count
            num_cols_template = ws.max_column if ws.max_column > 0 else len(df_final.columns)
            # ensure df_final has at least num_cols_template columns (append blanks)
            while len(df_final.columns) < num_cols_template:
                # add blank columns with placeholder names to allow positional write
                df_final[f"_extra_col_{len(df_final.columns)}"] = ""
            # write rows
            for r_idx, row in enumerate(df_final.itertuples(index=False, name=None), start=2):
                for c_idx in range(1, num_cols_template + 1):
                    # c_idx - 1 => column index in df_final
                    try:
                        val = row[c_idx - 1]
                    except Exception:
                        val = ""
                    ws.cell(row=r_idx, column=c_idx, value=val)
            print(f"📥 Aba {aba}: importados {len(df_alinhado)} registros (substituídas {len(estacoes_origem)} estações).")
        except Exception as e:
            print(f"⚠️ Erro ao processar aba {aba}: {e}")

    # salvar destino
    try:
        wb_dest.save(ARQUIVO_DESTINO)
        print("\n✅ Importação concluída e salva no arquivo destino.")
    except Exception as e:
        print(f"⚠️ Erro ao salvar arquivo destino: {e}")


# ----------------------------
# EXPORT: CGI até coluna V (single station)
# ----------------------------


def exportar_cgi_single():
    print("\n=== EXPORTAR CGI (ÚNICA ESTAÇÃO - até coluna V A..V) ===")
    estacao = input("👉 Digite o nome da estação para exportar: ").strip()
    if not estacao:
        print("⚠️ Nenhuma estação informada.")
        return
    est_norm = normalizar_coluna(estacao)
    destino = escolher_local_salvar(f"Solicitacao_CGI_{estacao}.xlsx")
    if not destino:
        print("⚠️ Nenhum local selecionado.")
        return

    try:
        wb_template = load_workbook(ARQUIVO_DESTINO, data_only=True)
    except Exception as e:
        print(f"⚠️ Erro ao abrir arquivo destino/template: {e}")
        return

    # criar livro de export baseado no template para manter cabeçalho/estilos
    try:
        wb_export = load_workbook(ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro ao abrir arquivo destino para cópia: {e}")
        return

    # manter apenas abas 2G/3G/4G/5G
    for s in list(wb_export.sheetnames):
        if s not in ABAS_PRINCIPAIS:
            try:
                wb_export.remove(wb_export[s])
            except Exception:
                pass

    # processar cada aba
    for aba in ABAS_PRINCIPAIS:
        print(f"Processando aba: {aba}")
        if aba not in wb_export.sheetnames:
            print(f"⚠️ Aba {aba} ausente no arquivo destino. Pulando.")
            continue
        ws_export = wb_export[aba]
        # limpar valores preservando cabeçalho
        _limpar_aba_preservar_header(ws_export)
        # cabeçalho do template (limitar a V)
        header_vals = []
        try:
            ws_template = wb_template[aba] if aba in wb_template.sheetnames else None
            if ws_template:
                header_vals = [ws_template.cell(row=1, column=i).value for i in range(1, MAX_COL_EXPORT_V + 1)]
            else:
                # fallback: take existing header from export sheet
                header_vals = [ws_export.cell(row=1, column=i).value for i in range(1, MAX_COL_EXPORT_V + 1)]
        except Exception:
            header_vals = [ws_export.cell(row=1, column=i).value for i in range(1, MAX_COL_EXPORT_V + 1)]
        header_vals = _sanitize_header_list(header_vals, ensure_length=MAX_COL_EXPORT_V)
        # ensure column K blank
        if len(header_vals) >= COLUMN_K_INDEX:
            header_vals[COLUMN_K_INDEX - 1] = ""
        # write header row (A..V)
        for i, hv in enumerate(header_vals, start=1):
            ws_export.cell(row=1, column=i, value=hv)
        # read data from destination
        df = _ler_sheet_df_safe(ARQUIVO_DESTINO, aba)
        if df.empty:
            print(f"ℹ️ Aba {aba}: sem dados no destino. Exportada apenas com cabeçalho.")
            continue
        # drop Unnamed columns
        try:
            df = df.loc[:, ~df.columns.str.contains("^Unnamed", na=False)]
        except Exception:
            df.columns = ["" if "Unnamed" in str(c) else str(c) for c in df.columns]
        # ensure header length cut
        if df.shape[1] > MAX_COL_EXPORT_V:
            df = df.iloc[:, :MAX_COL_EXPORT_V]
        # find station column normalized
        norm_map = {normalizar_coluna(c): c for c in df.columns}
        if "ESTACAO" not in norm_map:
            print(f"⚠️ Aba {aba}: coluna 'ESTACAO' não encontrada. Pulando esta aba.")
            continue
        est_col_real = norm_map["ESTACAO"]
        df[est_col_real] = df[est_col_real].astype(str).apply(normalizar_coluna)
        df_f = df[df[est_col_real] == est_norm].copy()
        if df_f.empty:
            print(f"🔎 Aba {aba}: nenhum registro para esta estação.")
            continue
        # write rows into export sheet, preserving order up to V columns
        # map df columns to positional columns in export: if template has header names, we will attempt to match; else positional
        # simplest reliable approach: write df_f values by column index (0..MAX_COL_EXPORT_V-1)
        rows = df_f.values.tolist()
        # ensure every row has MAX_COL_EXPORT_V columns
        rows_fixed = []
        for r in rows:
            rlist = list(r)
            if len(rlist) < MAX_COL_EXPORT_V:
                rlist.extend([""] * (MAX_COL_EXPORT_V - len(rlist)))
            else:
                rlist = rlist[:MAX_COL_EXPORT_V]
            # enforce column K empty
            rlist[COLUMN_K_INDEX - 1] = ""
            rows_fixed.append(rlist)
        if rows_fixed:
            ws_export.cell(row=2, column=1, value=None)  # ensure exists
            for ridx, rvals in enumerate(rows_fixed, start=2):
                for cidx, val in enumerate(rvals, start=1):
                    ws_export.cell(row=ridx, column=cidx, value=val)
        print(f"✅ Aba {aba}: exportados {len(rows_fixed)} registros (até coluna V).")

    try:
        wb_export.save(destino)
        print(f"\n✅ Export concluído: {destino}")
    except Exception as e:
        print(f"⚠️ Erro ao salvar arquivo exportado: {e}")


# ----------------------------
# EXPORT MULTI (múltiplas estações até V)
# ----------------------------


def exportar_cgi_multiple():
    print("\n=== EXPORTAR CGI (MÚLTIPLAS ESTAÇÕES - até coluna V) ===")
    entrada = input("👉 Digite as estações separadas por vírgula: ").strip()
    if not entrada:
        print("⚠️ Nenhuma estação informada.")
        return
    estacoes = [s.strip() for s in entrada.split(",") if s.strip()]
    est_norms = [normalizar_coluna(s) for s in estacoes]
    destino = escolher_local_salvar(f"Solicitacao_CGI_{'_'.join(estacoes)}.xlsx")
    if not destino:
        print("⚠️ Exportação cancelada.")
        return

    try:
        wb_template = load_workbook(ARQUIVO_DESTINO, data_only=True)
        wb_export = load_workbook(ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro abrindo arquivo destino: {e}")
        return

    for s in list(wb_export.sheetnames):
        if s not in ABAS_PRINCIPAIS:
            try:
                wb_export.remove(wb_export[s])
            except Exception:
                pass

    for aba in ABAS_PRINCIPAIS:
        print(f"Processando aba: {aba}")
        if aba not in wb_export.sheetnames:
            print(f"⚠️ Aba {aba} ausente no template. Pulando.")
            continue
        ws_export = wb_export[aba]
        _limpar_aba_preservar_header(ws_export)
        # header A..V
        header_vals = []
        ws_template = None
        try:
            ws_template = wb_template[aba] if aba in wb_template.sheetnames else None
        except Exception:
            ws_template = None
        if ws_template:
            header_vals = [ws_template.cell(row=1, column=i).value for i in range(1, MAX_COL_EXPORT_V + 1)]
        else:
            header_vals = [ws_export.cell(row=1, column=i).value for i in range(1, MAX_COL_EXPORT_V + 1)]
        header_vals = _sanitize_header_list(header_vals, ensure_length=MAX_COL_EXPORT_V)
        header_vals[COLUMN_K_INDEX - 1] = ""
        for i, hv in enumerate(header_vals, start=1):
            ws_export.cell(row=1, column=i, value=hv)
        # read data
        df = _ler_sheet_df_safe(ARQUIVO_DESTINO, aba)
        if df.empty:
            print(f"ℹ️ Aba {aba}: vazia. Exportada apenas com cabeçalho.")
            continue
        try:
            df = df.loc[:, ~df.columns.str.contains("^Unnamed", na=False)]
        except Exception:
            df.columns = ["" if "Unnamed" in str(c) else str(c) for c in df.columns]
        if df.shape[1] > MAX_COL_EXPORT_V:
            df = df.iloc[:, :MAX_COL_EXPORT_V]
        map_norm = {normalizar_coluna(c): c for c in df.columns}
        if "ESTACAO" not in map_norm:
            print(f"⚠️ Aba {aba}: coluna ESTACAO não encontrada. Pulando.")
            continue
        est_col_real = map_norm["ESTACAO"]
        df[est_col_real] = df[est_col_real].astype(str).apply(normalizar_coluna)
        df_f = df[df[est_col_real].isin(est_norms)].copy()
        if df_f.empty:
            print(f"🔎 Aba {aba}: nenhuma das estações encontradas.")
            continue
        rows = df_f.values.tolist()
        rows_fixed = []
        for r in rows:
            rlist = list(r)
            if len(rlist) < MAX_COL_EXPORT_V:
                rlist.extend([""] * (MAX_COL_EXPORT_V - len(rlist)))
            else:
                rlist = rlist[:MAX_COL_EXPORT_V]
            # enforce K blank
            rlist[COLUMN_K_INDEX - 1] = ""
            rows_fixed.append(rlist)
        for ridx, rvals in enumerate(rows_fixed, start=2):
            for cidx, val in enumerate(rvals, start=1):
                ws_export.cell(row=ridx, column=cidx, value=val)
        print(f"✅ Aba {aba}: exportados {len(rows_fixed)} registros (múltiplas estações).")

    try:
        wb_export.save(destino)
        print(f"\n✅ Export múltiplo concluído: {destino}")
    except Exception as e:
        print(f"⚠️ Erro ao salvar arquivo exportado: {e}")


# ----------------------------
# EXPORT PLANO COMPLETO (múltiplas estações) - todas colunas
# ----------------------------


def exportar_plano_completo_multiple():
    print("\n=== EXPORTAR PLANO COMPLETO (MÚLTIPLAS ESTAÇÕES - TODAS AS COLUNAS) ===")
    entrada = input("👉 Digite as estações separadas por vírgula: ").strip()
    if not entrada:
        print("⚠️ Nenhuma estação informada.")
        return
    estacoes = [s.strip() for s in entrada.split(",") if s.strip()]
    est_norms = [normalizar_coluna(s) for s in estacoes]
    destino = escolher_local_salvar(f"PlanoCompleto_{'_'.join(estacoes)}.xlsx")
    if not destino:
        print("⚠️ Exportação cancelada.")
        return

    try:
        wb_template = load_workbook(ARQUIVO_DESTINO, data_only=True)
        wb_export = load_workbook(ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro ao abrir arquivo destino: {e}")
        return

    # keep only ABAS_PRINCIPAIS sheets
    for s in list(wb_export.sheetnames):
        if s not in ABAS_PRINCIPAIS:
            try:
                wb_export.remove(wb_export[s])
            except Exception:
                pass

    for aba in ABAS_PRINCIPAIS:
        print(f"Processando aba: {aba}")
        ws_export = wb_export[aba] if aba in wb_export.sheetnames else None
        if ws_export is None:
            print(f"⚠️ Aba {aba} não existe. Pulando.")
            continue
        _limpar_aba_preservar_header(ws_export)
        ws_template = wb_template[aba] if aba in wb_template.sheetnames else None
        template_header_vals = []
        if ws_template:
            template_header_vals = [ws_template.cell(row=1, column=i).value for i in range(1, ws_template.max_column + 1)]
            template_header_vals = [("" if (isinstance(h, str) and h.strip().lower().startswith("unnamed")) else h) for h in template_header_vals]
        # read df
        df = _ler_sheet_df_safe(ARQUIVO_DESTINO, aba)
        if df.empty:
            # write template header if exists
            for i, h in enumerate(template_header_vals, start=1):
                ws_export.cell(row=1, column=i, value=h)
            print(f"ℹ️ Aba {aba}: sem dados. Exportada com apenas cabeçalho.")
            continue
        try:
            df = df.loc[:, ~df.columns.str.contains("^Unnamed", na=False)]
        except Exception:
            df.columns = ["" if "Unnamed" in str(c) else str(c) for c in df.columns]
        # station column detection
        map_norm = {normalizar_coluna(c): c for c in df.columns}
        if "ESTACAO" not in map_norm:
            # write only template header
            for i, h in enumerate(template_header_vals, start=1):
                ws_export.cell(row=1, column=i, value=h)
            print(f"⚠️ Aba {aba}: coluna ESTACAO não encontrada. Exportada apenas com cabeçalho.")
            continue
        est_col_real = map_norm["ESTACAO"]
        df[est_col_real] = df[est_col_real].astype(str).apply(normalizar_coluna)
        df_f = df[df[est_col_real].isin(est_norms)].copy()
        if df_f.empty:
            for i, h in enumerate(template_header_vals, start=1):
                ws_export.cell(row=1, column=i, value=h)
            print(f"🔎 Aba {aba}: nenhuma das estações encontradas. Exportada com cabeçalho.")
            continue
        # build final header: template_header_vals + any df columns not in template (preserve order)
        template_norm = [normalizar_coluna(h) for h in template_header_vals]
        final_header = list(template_header_vals)
        for c in df_f.columns:
            if normalizar_coluna(c) not in template_norm:
                final_header.append(c)
        # write header
        for ci, h in enumerate(final_header, start=1):
            hv = "" if (isinstance(h, str) and h.strip().lower().startswith("unnamed")) else h
            ws_export.cell(row=1, column=ci, value=hv)
        # write rows
        for ri, (_, row) in enumerate(df_f.iterrows(), start=2):
            for ci, colname in enumerate(final_header, start=1):
                try:
                    # use safe accessor
                    if colname in df_f.columns:
                        val = row.get(colname, "")
                    else:
                        # try normalized matches
                        val = ""
                        for existing_col in df_f.columns:
                            if normalizar_coluna(existing_col) == normalizar_coluna(colname):
                                val = row.get(existing_col, "")
                                break
                except Exception:
                    val = ""
                ws_export.cell(row=ri, column=ci, value=val)
        print(f"✅ Aba {aba}: exportados {len(df_f)} registros (plano completo).")
    try:
        wb_export.save(destino)
        print(f"\n✅ Export Plano Completo concluído: {destino}")
    except Exception as e:
        print(f"⚠️ Erro ao salvar arquivo exportado: {e}")


# ----------------------------
# REMOVER estação
# ----------------------------


def remover_cgi():
    print("\n=== REMOVER CGI ===")
    estacao = input("👉 Digite o nome da estação para remover: ").strip()
    if not estacao:
        print("⚠️ Nenhuma estação informada.")
        return
    est_norm = normalizar_coluna(estacao)
    criar_backup_sobrescrever()
    try:
        wb = load_workbook(ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro ao abrir arquivo destino: {e}")
        return
    for aba in ABAS_PRINCIPAIS:
        print(f"Processando aba: {aba}")
        try:
            df = _ler_sheet_df_safe(ARQUIVO_DESTINO, aba)
            if df.empty:
                print(f"ℹ️ Aba {aba} vazia. Pulando.")
                continue
            df.columns = [str(c) for c in df.columns]
            map_norm = {normalizar_coluna(c): c for c in df.columns}
            if "ESTACAO" not in map_norm:
                print(f"⚠️ Aba {aba}: coluna ESTACAO não encontrada. Pulando.")
                continue
            est_col_real = map_norm["ESTACAO"]
            before = len(df)
            df_kept = df[~df[est_col_real].astype(str).apply(normalizar_coluna).eq(est_norm)].copy()
            removed = before - len(df_kept)
            ws = wb[aba]
            # clear and write header + rows
            for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
                for cell in row:
                    cell.value = None
            for ci, cname in enumerate(df_kept.columns, start=1):
                ws.cell(row=1, column=ci, value=cname)
            for ri, row_vals in enumerate(df_kept.values.tolist(), start=2):
                for ci, val in enumerate(row_vals, start=1):
                    ws.cell(row=ri, column=ci, value=val)
            print(f"🗑️ Aba {aba}: removidos {removed} registros para estação {estacao}")
        except Exception as e:
            print(f"⚠️ Erro processando aba {aba}: {e}")
    try:
        wb.save(ARQUIVO_DESTINO)
        print("✅ Remoção concluída e arquivo salvo.")
    except Exception as e:
        print(f"⚠️ Erro ao salvar arquivo destino: {e}")


# ----------------------------
# GERAR SCRIPTING (single/multi) + ajustes enode/gnode name & UF
# ----------------------------


def _first_char_trim(source_value: str) -> str:
    if source_value is None:
        return ""
    s = str(source_value)
    return s[1:] if len(s) > 1 else ""


def _uf_from_station(station: str) -> str:
    s = station.strip().upper()
    if len(s) >= 2:
        prefix = s[:2]
        if prefix in ("SM", "SI"):
            return "SP"
        if prefix in ("RJ", "RS"):
            return prefix
    return ""


def gerar_scripting_single():
    print("\n=== GERAR SCRIPTING (1 estação) ===")
    est = input("👉 Digite o nome da estação: ").strip()
    if not est:
        print("⚠️ Nenhuma estação informada.")
        return
    gerar_scripting_multi([est])


def gerar_scripting_multi(estacoes: Optional[List[str]] = None):
    import shutil
    from tempfile import NamedTemporaryFile

    if estacoes is None:
        entrada = input("👉 Digite as estações separadas por vírgula: ").strip()
        if not entrada:
            print("⚠️ Nenhuma estação informada.")
            return
        estacoes = [s.strip() for s in entrada.split(",") if s.strip()]
    est_norms = [normalizar_coluna(s) for s in estacoes]
    print(f"\nGerando scripting para estações: {', '.join(estacoes)}")

    mapeamentos = {
        "3G": {
            "script": "3G_Scripting",
            "map": {
                "nodeBName": ["NODEB", "NODE_B", "ENODEB"],
                "rncName": ["RNC_DESTINO", "RNC"],
                "cellName": ["CELULA", "CELLNAME"],
                "cellId": ["CI_DESTINO", "CI_DESTINO", "CI"],
                "localCell": ["CI_DESTINO", "CI"],
                "lac": ["LAC_DESTINO", "LAC"],
                "ura": ["URA"],
                "rac": ["RAC"],
                "uarfcnDl": ["DL_UARFCN", "DL_EARFCN"],
                "uarfcnUl": ["UL_UARFCN", "UL_EARFCN"],
                "frequencyBand": ["FREQ_BAND", "FREQ"],
                "band": ["BANDA", "BAND"],
                "psc": ["PSC"],
                "latitude": ["LAT", "LATITUDE"],
                "longitude": ["LONG", "LONGITUDE"],
                "azimuth": ["AZ", "AZIMUTH"]
            },
            "fixed": {"noOfTxAntennas": 2, "noOfRxAntennas": 2}
        },
        "4G": {
            "script": "4G_Scripting",
            "map": {
                "cellName": ["CELULA", "CELLNAME"],
                "tac": ["TAC"],
                "cellId": ["CI", "CELLID"],
                "enodeBId": ["ENBID", "ENODEBID", "ENODEB"],
                "earfcnDl": ["DL_EARFCN", "EARFCN"],
                "earfcnUl": ["UL_EARFCN", "EARFCN"],
                "frequencyBand": ["FREQ_BAND", "FREQ"],
                "bw": ["BW", "BANDWIDTH"],
                "physicalLayerCellIdGroup": ["PCI_GROUP", "PCI_GROUP", "PCI_GROUP"],
                "physicalLayerSubCellId": ["PCI_SUB_CELL", "PCI_SUB_CELL"],
                "rsi": ["RSI"],
                "latitude": ["LAT", "LATITUDE"],
                "longitude": ["LONG", "LONGITUDE"]
            },
            "fixed": {"MCC": 724, "MNC": 5, "noOfTxAntennas": 4, "noOfRxAntennas": 4}
        },
        "5G": {
            "script": "5G_Scripting",
            "map": {
                "cellName": ["CELULA", "CELLNAME"],
                "tac": ["TAC_NR"],
                "cellId": ["CI", "CI_DESTINO"],
                "gnodeBId": ["GNBID", "G_NODEB_ID", "GNB_ID"],
                "arfcnDl": ["DL_NARFCN", "ARFCN"],
                "arfcnValueNRDl": ["SSB_FREQ", "SSB FREQ"],
                "frequencyBand": ["FREQ_BAND", "FREQ"],
                "bw": ["BW", "BANDWIDTH"],
                "pci": ["PCI"],
                "rsi": ["RSI"],
                "latitude": ["LAT", "LATITUDE"],
                "longitude": ["LONG", "LONGITUDE"]
            },
            "fixed": {"MCC": 724, "MNC": 5, "gNBIdLength": 27, "subCarrierSpacing": 30}
        }
    }

    # tenta abrir destino só pra checar disponibilidade de leitura (usado só mais adiante)
    try:
        _ = listar_abas_xlsx(ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro acessando arquivo destino: {e}")
        return

    for tech, cfg in mapeamentos.items():
        base_sheet = tech
        script_sheet = cfg["script"]
        print(f"\nProcessando {tech} -> {script_sheet}")

        # checagens iniciais das abas no disco
        abas = listar_abas_xlsx(ARQUIVO_DESTINO)
        if base_sheet not in abas:
            print(f"⚠️ Aba base {base_sheet} não encontrada. Pulando.")
            continue
        if script_sheet not in abas:
            print(f"⚠️ Aba scripting {script_sheet} não encontrada. Pulando.")
            continue

        # ler base atual do disco (garante versão atual)
        df_base = _ler_sheet_df_safe(ARQUIVO_DESTINO, base_sheet)
        if df_base.empty:
            print(f"ℹ️ Aba base {base_sheet} vazia. Limpando script e pulando.")
            # garante que a aba de script seja limpa mantendo header
            try:
                wb_tmp = load_workbook(ARQUIVO_DESTINO)
                ws_clear = wb_tmp[script_sheet]
                _limpar_aba_preservar_header(ws_clear)
                try:
                    wb_tmp.save(ARQUIVO_DESTINO)
                except PermissionError:
                    # salva em temp se necessário
                    with NamedTemporaryFile(delete=False, suffix=".xlsx") as tmpf:
                        tmp_path = tmpf.name
                    wb_tmp.save(tmp_path)
                    print(f"⚠️ Não foi possível salvar direto; script limpo salvo em {tmp_path}.")
                wb_tmp.close()
            except Exception:
                pass
            continue

        # normaliza colunas e encontra coluna ESTACAO
        df_base.columns = [str(c) for c in df_base.columns]
        map_norm = {normalizar_coluna(c): c for c in df_base.columns}
        if "ESTACAO" not in map_norm:
            print(f"⚠️ Aba base {base_sheet}: ESTACAO não encontrada. Pulando.")
            continue
        est_col = map_norm["ESTACAO"]
        df_base[est_col] = df_base[est_col].astype(str).apply(normalizar_coluna)

        # filtra por estações solicitadas
        df_filtered = df_base[df_base[est_col].isin(est_norms)].copy()
        if df_filtered.empty:
            print(f"ℹ️ Nenhum registro em {base_sheet} para as estações solicitadas. Limpando script e pulando.")
            try:
                wb_tmp = load_workbook(ARQUIVO_DESTINO)
                ws_script_clear = wb_tmp[script_sheet]
                _limpar_aba_preservar_header(ws_script_clear)
                try:
                    wb_tmp.save(ARQUIVO_DESTINO)
                except PermissionError:
                    with NamedTemporaryFile(delete=False, suffix=".xlsx") as tmpf:
                        tmp_path = tmpf.name
                    wb_tmp.save(tmp_path)
                    print(f"⚠️ Não foi possível salvar direto; limpeza salva em {tmp_path}.")
                wb_tmp.close()
            except Exception:
                pass
            continue

        # --- Ler cabeçalho de template FRESH (do disco) ---
        try:
            wb_template_live = load_workbook(ARQUIVO_DESTINO)
            ws_template_live = wb_template_live[script_sheet]
            template_headers = [cell.value if cell.value is not None else "" for cell in next(ws_template_live.iter_rows(min_row=1, max_row=1))]
            template_headers_norm = [normalizar_coluna(h) for h in template_headers]
            norm_to_template = dict(zip(template_headers_norm, template_headers))
            wb_template_live.close()
        except Exception as e:
            print(f"⚠️ Erro ao ler cabeçalho atual de {script_sheet}: {e}")
            continue

        rows_to_write = []
        df_cols_norm = [normalizar_coluna(c) for c in df_base.columns]

        # montar registros
        for _, row in df_filtered.iterrows():
            rec = {h: "" for h in template_headers}
            for target_field, candidates in cfg["map"].items():
                candidates_norm = [normalizar_coluna(c) for c in candidates]
                found_norm = None
                # match exato normalizado
                for cand in candidates_norm:
                    if cand in df_cols_norm:
                        found_norm = cand
                        break
                # fallback substring
                if not found_norm:
                    for cand in candidates_norm:
                        for col_norm in df_cols_norm:
                            if cand in col_norm or col_norm in cand:
                                found_norm = col_norm
                                break
                        if found_norm:
                            break
                val = ""
                if found_norm:
                    real_col = next((c for c in df_base.columns if normalizar_coluna(c) == found_norm), None)
                    if real_col is not None:
                        try:
                            val = row.get(real_col, "")
                        except Exception:
                            val = ""
                # map to template
                target_norm = normalizar_coluna(target_field)
                if target_norm in norm_to_template:
                    rec[norm_to_template[target_norm]] = val
                else:
                    placed = False
                    for i, th_norm in enumerate(template_headers_norm):
                        if target_norm and th_norm and (target_norm in th_norm or th_norm in target_norm):
                            rec[template_headers[i]] = val
                            placed = True
                            break
                    # se não encaixar, ignora

            # fixed values
            for fk, fv in cfg.get("fixed", {}).items():
                fk_norm = normalizar_coluna(fk)
                if fk_norm in norm_to_template:
                    rec[norm_to_template[fk_norm]] = fv

            # --- derived fields (ENODEB / GNODEB trimming, UF, CELLNAME, MNC/antennas) ---
            # 4G enodeBName (trim first char)
            if tech == "4G":
                enode_candidates = ["ENODEB", "ENODEB_NAME", "ENODEBID", "ENB_ID", "ENBID"]
                enode_found = None
                for c in df_base.columns:
                    if normalizar_coluna(c) in [normalizar_coluna(x) for x in enode_candidates]:
                        enode_found = c
                        break
                if enode_found:
                    full_enode = row.get(enode_found, "")
                    enode_trim = _first_char_trim(full_enode)
                    # place into template header if exists
                    if "ENODEBNAME" in norm_to_template:
                        rec[norm_to_template["ENODEBNAME"]] = enode_trim
                    else:
                        for i, th_norm in enumerate(template_headers_norm):
                            if "NODE" in th_norm and ("NAME" in th_norm or "NOME" in th_norm):
                                rec[template_headers[i]] = enode_trim
                                break
                uf_val = _uf_from_station(row.get(est_col, ""))
                if uf_val and "UF" in norm_to_template:
                    rec[norm_to_template["UF"]] = uf_val
                # MNC / antennas
                if "MNC" in norm_to_template:
                    rec[norm_to_template["MNC"]] = 5
                if "NOOFTXANTENNAS" in norm_to_template:
                    rec[norm_to_template["NOOFTXANTENNAS"]] = 4
                if "NOOFRXANTENNAS" in norm_to_template:
                    rec[norm_to_template["NOOFRXANTENNAS"]] = 4

            # 5G gnodeBName trimming
            if tech == "5G":
                gnode_candidates = ["GNODEB", "GNODEB_NAME", "G_NODEB", "G_NODEB_NAME"]
                gnode_found = None
                for c in df_base.columns:
                    if normalizar_coluna(c) in [normalizar_coluna(x) for x in gnode_candidates]:
                        gnode_found = c
                        break
                if gnode_found:
                    full_gnode = row.get(gnode_found, "")
                    gnode_trim = _first_char_trim(full_gnode)
                    if "GNODEBNAME" in norm_to_template:
                        rec[norm_to_template["GNODEBNAME"]] = gnode_trim
                    else:
                        for i, th_norm in enumerate(template_headers_norm):
                            if "GNODEB" in th_norm and ("NAME" in th_norm or "NOME" in th_norm):
                                rec[template_headers[i]] = gnode_trim
                                break
                uf_val = _uf_from_station(row.get(est_col, ""))
                if uf_val and "UF" in norm_to_template:
                    rec[norm_to_template["UF"]] = uf_val

            # 3G ensure cellName from CELULA
            if tech == "3G":
                if "CELLNAME" in norm_to_template:
                    cel_candidates = ["CELULA", "CELLNAME", "CELL_NAME"]
                    cel_found = None
                    for c in df_base.columns:
                        if normalizar_coluna(c) in [normalizar_coluna(x) for x in cel_candidates]:
                            cel_found = c
                            break
                    if cel_found:
                        rec[norm_to_template["CELLNAME"]] = row.get(cel_found, "")

            rows_to_write.append(rec)

        # --- Write rows: reload workbook and write safely ---
        try:
            wb_write = load_workbook(ARQUIVO_DESTINO)
            ws_script = wb_write[script_sheet]
            headers_exist = [cell.value for cell in ws_script[1] if cell.value]
            if not headers_exist:
                print(f"⚠️ Aba {script_sheet} sem cabeçalho, pulando escrita.")
                wb_write.close()
                continue

            if rows_to_write:
                _limpar_aba_preservar_header(ws_script)
                for rec in rows_to_write:
                    row_vals = [rec.get(h, "") if rec.get(h, "") is not None else "" for h in template_headers]
                    ws_script.append(row_vals)
                print(f"📝 Aba {script_sheet}: preenchida com {len(rows_to_write)} registros.")
            else:
                print(f"ℹ️ Nenhum registro novo para {script_sheet}, mantendo conteúdo anterior.")

            # salvar com tolerância a Excel aberto
            try:
                wb_write.save(ARQUIVO_DESTINO)
                print(f"💾 Alterações salvas em {ARQUIVO_DESTINO}.")
            except PermissionError:
                with NamedTemporaryFile(delete=False, suffix=".xlsx") as tmpf:
                    tmp_path = tmpf.name
                wb_write.save(tmp_path)
                print(f"⚠️ Arquivo aberto no Excel — alterações salvas em {tmp_path}.")
            finally:
                wb_write.close()
        except Exception as e:
            print(f"⚠️ Erro inesperado ao processar {script_sheet}: {e}")

    print("\n✅ Geração de scripting concluída.")




# ----------------------------
# Preencher Templates_NL (novo menu)
# ----------------------------


def preencher_template_nl():
    """
    Preenche as abas:
    - Template_NL_2G (mapeamento a partir da aba 2G)
    - Template_NL_3G (a partir da 3G)
    - Template_NL_4G_5G (priorizar 4G; adicionar 5G se também existir; comportamentos definidos nas regras)
    """
    print("\n=== PREENCHER TEMPLATES NL ===")
    estacao = input("👉 Digite o nome da estação para gerar os templates NL: ").strip()
    if not estacao:
        print("⚠️ Nenhuma estação informada.")
        return
    est_norm = normalizar_coluna(estacao)

    try:
        wb = load_workbook(ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro ao abrir arquivo destino: {e}")
        return

    # helper for simple mapping copy with fixed values
    def _fill_template_sheet(template_sheet_name: str, source_df: pd.DataFrame, mapping: List[Dict], fixed_vals: Dict[str, Any]):
        """
        mapping: list of dicts with keys: target_col_header_in_template, source_col_candidates (list)
        fixed_vals: dict target_col -> fixed value
        """
        if template_sheet_name not in wb.sheetnames:
            print(f"⚠️ Aba {template_sheet_name} não encontrada no destino. Pulando.")
            return 0
        ws_tpl = wb[template_sheet_name]
        # read template header exact names
        tpl_headers = [cell.value if cell.value is not None else "" for cell in next(ws_tpl.iter_rows(min_row=1, max_row=1))]
        tpl_headers_norm = [normalizar_coluna(h) for h in tpl_headers]
        # clear content below header
        _limpar_aba_preservar_header(ws_tpl)
        rows_to_put = []
        if source_df is None or source_df.empty:
            # nothing to put, leave blank
            return 0
        # ensure source_df columns normalized mapping
        for _, r in source_df.iterrows():
            rec = {h: "" for h in tpl_headers}
            # apply mapping list
            for map_item in mapping:
                tgt = map_item["target"]
                candidates = map_item.get("source_candidates", [])
                val = ""
                # try to find first candidate in source_df columns
                for cand in candidates:
                    for sc in source_df.columns:
                        if normalizar_coluna(sc) == normalizar_coluna(cand):
                            val = r.get(sc, "")
                            break
                    if val != "":
                        break
                # if still empty, try substring matches
                if val == "":
                    for cand in candidates:
                        cand_n = normalizar_coluna(cand)
                        for sc in source_df.columns:
                            if cand_n in normalizar_coluna(sc):
                                val = r.get(sc, "")
                                break
                        if val != "":
                            break
                # put into template if template has that header
                tgt_n = normalizar_coluna(tgt)
                if tgt_n in tpl_headers_norm:
                    idx = tpl_headers_norm.index(tgt_n)
                    rec[tpl_headers[idx]] = val
                else:
                    # try to find similar header
                    for i, thn in enumerate(tpl_headers_norm):
                        if tgt_n in thn or thn in tgt_n:
                            rec[tpl_headers[i]] = val
                            break
            # apply fixed values
            for fk, fv in fixed_vals.items():
                fk_n = normalizar_coluna(fk)
                if fk_n in tpl_headers_norm:
                    rec[tpl_headers[tpl_headers_norm.index(fk_n)]] = fv
            rows_to_put.append(rec)
        # write rows preserving template header order
        for rec in rows_to_put:
            ws_tpl.append([rec.get(h, "") for h in tpl_headers])
        return len(rows_to_put)

    # Template NL 2G mapping
    # Template_NL_2G: Cell Name-> CELULA, Technology-> "2G", Latitude-> LAT, Longitude-> LONG, Azimuth->AZ,
    # Frequency Band-> BANDA, Antenna Model Name-> "CustomAntenna01", Antenna Beam Width-> "65", Layer Name->BANDA,
    # Max Num Of Intra Layer Relations-> "40", Max Num Of Inter Layer Relations-> "40",
    # Neighbours Searching Radius-> "5000", BSCNAME->BSC_DESTINO, BCCHNO->BCCH, LAC->LAC, CELLID->CI
    try:
        df2g = _ler_sheet_df_safe(ARQUIVO_DESTINO, "2G")
    except Exception:
        df2g = pd.DataFrame()
    mapping_2g = [
        {"target": "Cell Name", "source_candidates": ["CELULA", "CELLNAME"]},
        {"target": "Technology", "source_candidates": []},
        {"target": "Latitude", "source_candidates": ["LAT", "LATITUDE"]},
        {"target": "Longitude", "source_candidates": ["LONG", "LONGITUDE"]},
        {"target": "Azimuth", "source_candidates": ["AZ", "AZIMUTH"]},
        {"target": "Frequency Band", "source_candidates": ["BANDA", "FREQ BAND"]},
        {"target": "Antenna Model Name", "source_candidates": []},
        {"target": "Antenna Beam Width", "source_candidates": []},
        {"target": "Layer Name", "source_candidates": ["BANDA", "FREQ BAND"]},
        {"target": "Max Num Of Intra Layer Relations", "source_candidates": []},
        {"target": "Max Num Of Inter Layer Relations", "source_candidates": []},
        {"target": "Neighbours Searching Radius", "source_candidates": []},
        {"target": "BSCNAME", "source_candidates": ["BSC_DESTINO", "BSC DESTINO", "BSC"]},
        {"target": "BCCHNO", "source_candidates": ["BCCH", "BCCHNO"]},
        {"target": "LAC", "source_candidates": ["LAC", "LAC_DESTINO"]},
        {"target": "CELLID", "source_candidates": ["CI", "CI_DESTINO"]}
    ]
    fixed_2g = {
        "Technology": "2G",
        "Antenna Model Name": "CustomAntenna01",
        "Antenna Beam Width": "65",
        "Max Num Of Intra Layer Relations": "40",
        "Max Num Of Inter Layer Relations": "40",
        "Neighbours Searching Radius": "5000"
    }
    count2 = _fill_template_sheet(TEMPLATE_NL_SHEETS["2G"], df2g[df2g.apply(lambda r: normalizar_coluna(str(r.get('ESTACAO') or r.get('ESTAÇÃO') or "")) == est_norm, axis=1)] if not df2g.empty else pd.DataFrame(), mapping_2g, fixed_2g)
    print(f"Template_NL_2G: preenchidos {count2} registros.")

    # Template NL 3G
    # Mapping given in prompt
    try:
        df3g = _ler_sheet_df_safe(ARQUIVO_DESTINO, "3G")
    except Exception:
        df3g = pd.DataFrame()
    mapping_3g = [
        {"target": "Cell Name", "source_candidates": ["CELULA", "CELLNAME"]},
        {"target": "Technology", "source_candidates": []},
        {"target": "Latitude", "source_candidates": ["LAT", "LATITUDE"]},
        {"target": "Longitude", "source_candidates": ["LONG", "LONGITUDE"]},
        {"target": "Azimuth", "source_candidates": ["AZ", "AZIMUTH"]},
        {"target": "Frequency Band", "source_candidates": ["BANDA", "FREQ BAND"]},
        {"target": "Antenna Model Name", "source_candidates": []},
        {"target": "Antenna Beam Width", "source_candidates": []},
        {"target": "Layer Name", "source_candidates": ["DL UARFCN", "DL_UARFCN"]},
        {"target": "Max Num Of Intra Layer Relations", "source_candidates": []},
        {"target": "Max Num Of Inter Layer Relations", "source_candidates": []},
        {"target": "Neighbours Searching Radius", "source_candidates": []},
        {"target": "RNCNAME", "source_candidates": ["RNC_DESTINO", "RNC DESTINO", "RNC"]},
        {"target": "Cell ID", "source_candidates": ["CI_DESTINO", "CI DESTINO", "CI"]},
        {"target": "LAC", "source_candidates": ["LAC_DESTINO", "LAC DESTINO", "LAC"]},
        {"target": "RAC", "source_candidates": ["RAC"]},
        {"target": "UARFCN UL", "source_candidates": ["UL UARFCN", "UL_UARFCN"]},
        {"target": "CPICHPOWER", "source_candidates": []},
        {"target": "PSC", "source_candidates": ["PSC"]}
    ]
    fixed_3g = {
        "Technology": "3G",
        "Antenna Model Name": "CustomAntenna01",
        "Antenna Beam Width": "65",
        "Max Num Of Intra Layer Relations": "40",
        "Max Num Of Inter Layer Relations": "40",
        "Neighbours Searching Radius": "5000",
        "CPICHPOWER": ""
    }
    count3 = _fill_template_sheet(TEMPLATE_NL_SHEETS["3G"], df3g[df3g.apply(lambda r: normalizar_coluna(str(r.get('ESTACAO') or r.get('ESTAÇÃO') or "")) == est_norm, axis=1)] if not df3g.empty else pd.DataFrame(), mapping_3g, fixed_3g)
    print(f"Template_NL_3G: preenchidos {count3} registros.")

    # Template NL 4G_5G -> priority: fill 4G entries first (if exist), then 5G entries appended
    try:
        df4g = _ler_sheet_df_safe(ARQUIVO_DESTINO, "4G")
    except Exception:
        df4g = pd.DataFrame()
    try:
        df5g = _ler_sheet_df_safe(ARQUIVO_DESTINO, "5G")
    except Exception:
        df5g = pd.DataFrame()

    # mapping for 4G
    mapping_4g = [
        {"target": "Cell Name", "source_candidates": ["CELULA", "CELLNAME"]},
        {"target": "Technology", "source_candidates": []},
        {"target": "Latitude", "source_candidates": ["LAT", "LATITUDE"]},
        {"target": "Longitude", "source_candidates": ["LONG", "LONGITUDE"]},
        {"target": "Azimuth", "source_candidates": ["AZ", "AZIMUTH"]},
        {"target": "Frequency Band", "source_candidates": ["BANDA", "FREQ BAND"]},
        {"target": "Antenna Model Name", "source_candidates": []},
        {"target": "Antenna Beam Width", "source_candidates": []},
        {"target": "Layer Name", "source_candidates": ["DL EARFCN", "DL_EARFCN"]},
        {"target": "Max Num Of Intra Layer Relations", "source_candidates": []},
        {"target": "Max Num Of Inter Layer Relations", "source_candidates": []},
        {"target": "Neighbours Searching Radius", "source_candidates": []},
        {"target": "Node ID", "source_candidates": ["ENBID", "ENODEBID", "ENB_ID"]},
        {"target": "Node NAME", "source_candidates": ["ENODEB", "ENODEB_NAME"]},
        {"target": "physicalLayerCellIdGroup", "source_candidates": ["PCI GROUP", "PCI_GROUP"]},
        {"target": "physicalLayerSubCellId", "source_candidates": ["PCI SUB CELL", "PCI_SUB_CELL"]},
        {"target": "PCI", "source_candidates": ["PCI"]},
        {"target": "TAC", "source_candidates": ["TAC"]},
        {"target": "CI", "source_candidates": ["CI", "ECI", "CI_DESTINO"]}
    ]
    fixed_4g = {
        "Technology": "4G",
        "Antenna Model Name": "CustomAntenna01",
        "Antenna Beam Width": "65",
        "Max Num Of Intra Layer Relations": "60",
        "Max Num Of Inter Layer Relations": "60",
        "Neighbours Searching Radius": "2000",
        # GNB length and others left blank when filling 4G (per spec)
    }

    # mapping for 5G
    mapping_5g = [
        {"target": "Cell Name", "source_candidates": ["CELULA", "CELLNAME"]},
        {"target": "Technology", "source_candidates": []},
        {"target": "Latitude", "source_candidates": ["LAT", "LATITUDE"]},
        {"target": "Longitude", "source_candidates": ["LONG", "LONGITUDE"]},
        {"target": "Azimuth", "source_candidates": ["AZ", "AZIMUTH"]},
        {"target": "Frequency Band", "source_candidates": ["BANDA", "FREQ BAND"]},
        {"target": "Antenna Model Name", "source_candidates": []},
        {"target": "Antenna Beam Width", "source_candidates": []},
        {"target": "Layer Name", "source_candidates": ["SSB FREQ", "SSB_FREQ"]},
        {"target": "Max Num Of Intra Layer Relations", "source_candidates": []},
        {"target": "Max Num Of Inter Layer Relations", "source_candidates": []},
        {"target": "Neighbours Searching Radius", "source_candidates": []},
        {"target": "Node ID", "source_candidates": ["GNBID", "G_NODEB_ID", "GNB ID"]},
        {"target": "Node NAME", "source_candidates": ["GNODEB", "GNODEB_NAME"]},
        {"target": "physicalLayerCellIdGroup", "source_candidates": ["PCI GROUP", "PCI_GROUP"]},
        {"target": "physicalLayerSubCellId", "source_candidates": ["PCI SUB CELL", "PCI_SUB_CELL"]},
        {"target": "PCI", "source_candidates": ["PCI"]},
        {"target": "TAC", "source_candidates": ["TAC_NR"]},
        {"target": "CI", "source_candidates": ["CI", "CI_DESTINO", "GCI"]},
        {"target": "IP_NL_ 5G", "source_candidates": ["IP NL"]}
    ]
    fixed_5g = {
        "Technology": "5G",
        "Antenna Model Name": "CustomAntenna01",
        "Antenna Beam Width": "65",
        "Max Num Of Intra Layer Relations": "60",
        "Max Num Of Inter Layer Relations": "60",
        "Neighbours Searching Radius": "2000",
        "GNB Lenght": "27",
        "Sub Carrier Spacing": "30"
    }

    # For Template_NL_4G_5G: first try 4G for the station, append 5G rows if present
    rows_added_total = 0
    # build combined df for this station
    df4g_station = df4g[df4g.apply(lambda r: normalizar_coluna(str(r.get('ESTACAO') or r.get('ESTAÇÃO') or "")) == est_norm, axis=1)] if not df4g.empty else pd.DataFrame()
    df5g_station = df5g[df5g.apply(lambda r: normalizar_coluna(str(r.get('ESTACAO') or r.get('ESTAÇÃO') or "")) == est_norm, axis=1)] if not df5g.empty else pd.DataFrame()

    # open template sheet
    tpl_sheet_name = TEMPLATE_NL_SHEETS["4G5G"]
    if tpl_sheet_name not in wb.sheetnames:
        print(f"⚠️ Aba {tpl_sheet_name} não encontrada no destino. Pulando preenchimento 4G/5G.")
    else:
        ws_tpl = wb[tpl_sheet_name]
        hdrs = [cell.value if cell.value is not None else "" for cell in next(ws_tpl.iter_rows(min_row=1, max_row=1))]
        hdrs_norm = [normalizar_coluna(h) for h in hdrs]
        _limpar_aba_preservar_header(ws_tpl)

        def _append_rows_for_df(source_df, mapping, fixed_values, is_5g=False):
            rows_local = []
            if source_df is None or source_df.empty:
                return 0
            for _, r in source_df.iterrows():
                rec = {h: "" for h in hdrs}
                # standard mapping
                for m in mapping:
                    tgt = m["target"]
                    candidates = m.get("source_candidates", [])
                    val = ""
                    for cand in candidates:
                        for sc in source_df.columns:
                            if normalizar_coluna(sc) == normalizar_coluna(cand):
                                val = r.get(sc, "")
                                break
                        if val != "":
                            break
                    if val == "":
                        # substring fallback
                        for cand in candidates:
                            cn = normalizar_coluna(cand)
                            for sc in source_df.columns:
                                if cn in normalizar_coluna(sc):
                                    val = r.get(sc, "")
                                    break
                            if val != "":
                                break
                    # Node NAME special: trim first char from ENODEB/GNODEB
                    if tgt == "Node NAME":
                        # candidates likely ENODEB (4G) or GNODEB (5G)
                        node_name_val = ""
                        for sc in source_df.columns:
                            if normalizar_coluna(sc) in ("ENODEB", "GNODEB", "ENODEB_NAME", "GNODEB_NAME"):
                                node_name_val = _first_char_trim(r.get(sc, ""))
                                break
                        val = node_name_val
                    # write to template rec
                    tgt_n = normalizar_coluna(tgt)
                    if tgt_n in hdrs_norm:
                        rec[hdrs[hdrs_norm.index(tgt_n)]] = val
                    else:
                        # attempt to find matching header by contains
                        for i, thn in enumerate(hdrs_norm):
                            if tgt_n and thn and (tgt_n in thn or thn in tgt_n):
                                rec[hdrs[i]] = val
                                break
                # fixed fields
                for fk, fv in fixed_values.items():
                    fk_n = normalizar_coluna(fk)
                    if fk_n in hdrs_norm:
                        rec[hdrs[hdrs_norm.index(fk_n)]] = fv
                # for 4G leave fields GNB length blank; for 5G set GNB length etc as requested
                if is_5g:
                    # set IP_NL_5G from column 'IP NL' if exists
                    ipnl_val = ""
                    for sc in source_df.columns:
                        if normalizar_coluna(sc) in ("IP_NL", "IP_NL_5G", "IP_NL_ 5G"):
                            ipnl_val = r.get(sc, "")
                            break
                    # put IP_NL into template if exists (match by header name)
                    for i, h in enumerate(hdrs):
                        if normalizar_coluna(h) in ("IP_NL", "IP_NL_5G", "IP_NL_5G"):
                            rec[h] = ipnl_val
                            break
                rows_local.append(rec)
            # append to ws_tpl
            for rec in rows_local:
                ws_tpl.append([rec.get(h, "") for h in hdrs])
            return len(rows_local)

        # append 4G first
        added4 = _append_rows_for_df(df4g_station, mapping_4g, fixed_4g, is_5g=False)
        # append 5G rows (append even if 4G exists — per your requirement we add 5G too after 4G)
        added5 = _append_rows_for_df(df5g_station, mapping_5g, fixed_5g, is_5g=True)
        rows_added_total = added4 + added5
        print(f"Template_NL_4G_5G: adicionados {rows_added_total} registros ({added4} 4G, {added5} 5G).")

    # save workbook
    try:
        wb.save(ARQUIVO_DESTINO)
        print("\n✅ Preenchimento dos templates NL concluído e salvo no arquivo destino.")
    except Exception as e:
        print(f"⚠️ Erro ao salvar arquivo destino: {e}")

def preencher_templates_nl_multiplas():
    """
    Expansão da função preencher_template_nl() para múltiplas estações.
    Mantém toda a lógica original e adiciona comportamento seguro de append.
    """
    print("\n=== PREENCHER TEMPLATES NL (MÚLTIPLAS ESTAÇÕES) ===")
    entrada = input("👉 Digite as estações (separadas por vírgula): ").strip()
    if not entrada:
        print("⚠️ Nenhuma estação informada.")
        return

    estacoes = [normalizar_coluna(e.strip()) for e in entrada.split(",") if e.strip()]
    print(f"📋 Estações selecionadas: {', '.join(estacoes)}")

    try:
        wb = load_workbook(ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro ao abrir arquivo destino: {e}")
        return

    # função auxiliar: escrever sem apagar conteúdo existente
    def _append_rows(ws, rows_to_put, tpl_headers):
        if not rows_to_put:
            return 0
        for rec in rows_to_put:
            ws.append([rec.get(h, "") for h in tpl_headers])
        return len(rows_to_put)

    # helper interno (adaptado do seu código)
    def _fill_template_sheet(template_sheet_name, source_df, mapping, fixed_vals):
        if template_sheet_name not in wb.sheetnames:
            print(f"⚠️ Aba {template_sheet_name} não encontrada. Pulando.")
            return 0
        ws_tpl = wb[template_sheet_name]
        tpl_headers = [cell.value if cell.value is not None else "" for cell in next(ws_tpl.iter_rows(min_row=1, max_row=1))]
        tpl_headers_norm = [normalizar_coluna(h) for h in tpl_headers]
        total_rows = 0
        if source_df is None or source_df.empty:
            return 0
        for _, r in source_df.iterrows():
            rec = {h: "" for h in tpl_headers}
            for map_item in mapping:
                tgt = map_item["target"]
                candidates = map_item.get("source_candidates", [])
                val = ""
                for cand in candidates:
                    for sc in source_df.columns:
                        if normalizar_coluna(sc) == normalizar_coluna(cand):
                            val = r.get(sc, "")
                            break
                    if val:
                        break
                if not val:
                    for cand in candidates:
                        for sc in source_df.columns:
                            if normalizar_coluna(cand) in normalizar_coluna(sc):
                                val = r.get(sc, "")
                                break
                        if val:
                            break
                tgt_n = normalizar_coluna(tgt)
                if tgt_n in tpl_headers_norm:
                    rec[tpl_headers[tpl_headers_norm.index(tgt_n)]] = val
            for fk, fv in fixed_vals.items():
                fk_n = normalizar_coluna(fk)
                if fk_n in tpl_headers_norm:
                    rec[tpl_headers[tpl_headers_norm.index(fk_n)]] = fv
            total_rows += _append_rows(ws_tpl, [rec], tpl_headers)
        return total_rows

    # === Leitura das abas fonte ===
    try:
        df2g = _ler_sheet_df_safe(ARQUIVO_DESTINO, "2G")
        df3g = _ler_sheet_df_safe(ARQUIVO_DESTINO, "3G")
        df4g = _ler_sheet_df_safe(ARQUIVO_DESTINO, "4G")
        df5g = _ler_sheet_df_safe(ARQUIVO_DESTINO, "5G")
    except Exception:
        df2g = df3g = df4g = df5g = pd.DataFrame()

    # === MAPEAMENTOS ===

    # 2G
    mapping_2g = [
        {"target": "Cell Name", "source_candidates": ["CELULA"]},
        {"target": "Technology", "source_candidates": []},
        {"target": "Latitude", "source_candidates": ["LAT"]},
        {"target": "Longitude", "source_candidates": ["LONG"]},
        {"target": "Azimuth", "source_candidates": ["AZ"]},
        {"target": "Frequency Band", "source_candidates": ["BANDA"]},
        {"target": "BSCNAME", "source_candidates": ["BSC_DESTINO"]},
        {"target": "BCCHNO", "source_candidates": ["BCCH"]},
        {"target": "LAC", "source_candidates": ["LAC"]},
        {"target": "CELLID", "source_candidates": ["CI"]}
    ]
    fixed_2g = {
        "Technology": "2G",
        "Antenna Model Name": "CustomAntenna01",
        "Antenna Beam Width": "65",
        "Max Num Of Intra Layer Relations": "40",
        "Max Num Of Inter Layer Relations": "40",
        "Neighbours Searching Radius": "5000"
    }

    # 3G
    mapping_3g = [
        {"target": "Cell Name", "source_candidates": ["CELULA"]},
        {"target": "Technology", "source_candidates": []},
        {"target": "Latitude", "source_candidates": ["LAT"]},
        {"target": "Longitude", "source_candidates": ["LONG"]},
        {"target": "Azimuth", "source_candidates": ["AZ"]},
        {"target": "Frequency Band", "source_candidates": ["BANDA"]},
        {"target": "RNCNAME", "source_candidates": ["RNC_DESTINO"]},
        {"target": "Cell ID", "source_candidates": ["CI_DESTINO", "CI"]},
        {"target": "LAC", "source_candidates": ["LAC_DESTINO", "LAC"]},
        {"target": "RAC", "source_candidates": ["RAC"]},
        {"target": "PSC", "source_candidates": ["PSC"]},
        {"target": "UARFCN UL", "source_candidates": ["UL_UARFCN"]},
        {"target": "Layer Name", "source_candidates": ["DL_UARFCN"]}
    ]
    fixed_3g = {
        "Technology": "3G",
        "Antenna Model Name": "CustomAntenna01",
        "Antenna Beam Width": "65",
        "Max Num Of Intra Layer Relations": "40",
        "Max Num Of Inter Layer Relations": "40",
        "Neighbours Searching Radius": "5000"
    }

    # 4G
    mapping_4g = [
        {"target": "Cell Name", "source_candidates": ["CELULA"]},
        {"target": "Technology", "source_candidates": []},
        {"target": "Latitude", "source_candidates": ["LAT"]},
        {"target": "Longitude", "source_candidates": ["LONG"]},
        {"target": "Azimuth", "source_candidates": ["AZ"]},
        {"target": "Frequency Band", "source_candidates": ["BANDA"]},
        {"target": "Node ID", "source_candidates": ["ENBID", "ENODEBID"]},
        {"target": "Node NAME", "source_candidates": ["ENODEB", "ENODEB_NAME"]},
        {"target": "PCI", "source_candidates": ["PCI"]},
        {"target": "TAC", "source_candidates": ["TAC"]},
        {"target": "CI", "source_candidates": ["CI", "ECI"]},
        {"target": "Layer Name", "source_candidates": ["DL_EARFCN"]}
    ]
    fixed_4g = {
        "Technology": "4G",
        "Antenna Model Name": "CustomAntenna01",
        "Antenna Beam Width": "65",
        "Max Num Of Intra Layer Relations": "60",
        "Max Num Of Inter Layer Relations": "60",
        "Neighbours Searching Radius": "2000"
    }

    # 5G
    mapping_5g = [
        {"target": "Cell Name", "source_candidates": ["CELULA"]},
        {"target": "Technology", "source_candidates": []},
        {"target": "Latitude", "source_candidates": ["LAT"]},
        {"target": "Longitude", "source_candidates": ["LONG"]},
        {"target": "Azimuth", "source_candidates": ["AZ"]},
        {"target": "Frequency Band", "source_candidates": ["BANDA"]},
        {"target": "Node ID", "source_candidates": ["GNBID"]},
        {"target": "Node NAME", "source_candidates": ["GNODEB", "GNODEB_NAME"]},
        {"target": "PCI", "source_candidates": ["PCI"]},
        {"target": "TAC", "source_candidates": ["TAC_NR"]},
        {"target": "CI", "source_candidates": ["CI", "CI_DESTINO"]},
        {"target": "Layer Name", "source_candidates": ["SSB_FREQ"]}
    ]
    fixed_5g = {
        "Technology": "5G",
        "Antenna Model Name": "CustomAntenna01",
        "Antenna Beam Width": "65",
        "Max Num Of Intra Layer Relations": "60",
        "Max Num Of Inter Layer Relations": "60",
        "Neighbours Searching Radius": "2000",
        "GNB Lenght": "27",
        "Sub Carrier Spacing": "30"
    }

    total_geral = 0
    for est_norm in estacoes:
        print(f"\n📡 Processando estação {est_norm}...")

        # --- 2G ---
        df2g_est = df2g[df2g.apply(lambda r: normalizar_coluna(str(r.get('ESTACAO', ''))) == est_norm, axis=1)] if not df2g.empty else pd.DataFrame()
        c2 = _fill_template_sheet(TEMPLATE_NL_SHEETS["2G"], df2g_est, mapping_2g, fixed_2g)
        print(f"  Template_NL_2G: +{c2}")

        # --- 3G ---
        df3g_est = df3g[df3g.apply(lambda r: normalizar_coluna(str(r.get('ESTACAO', ''))) == est_norm, axis=1)] if not df3g.empty else pd.DataFrame()
        c3 = _fill_template_sheet(TEMPLATE_NL_SHEETS["3G"], df3g_est, mapping_3g, fixed_3g)
        print(f"  Template_NL_3G: +{c3}")

        # --- 4G_5G ---
        tpl_4g5g = TEMPLATE_NL_SHEETS["4G5G"]
        if tpl_4g5g not in wb.sheetnames:
            print(f"⚠️ Aba {tpl_4g5g} não encontrada. Pulando.")
        else:
            ws_tpl = wb[tpl_4g5g]
            hdrs = [cell.value if cell.value else "" for cell in next(ws_tpl.iter_rows(min_row=1, max_row=1))]
            hdrs_norm = [normalizar_coluna(h) for h in hdrs]

            df4g_est = df4g[df4g.apply(lambda r: normalizar_coluna(str(r.get('ESTACAO', ''))) == est_norm, axis=1)] if not df4g.empty else pd.DataFrame()
            df5g_est = df5g[df5g.apply(lambda r: normalizar_coluna(str(r.get('ESTACAO', ''))) == est_norm, axis=1)] if not df5g.empty else pd.DataFrame()

            def _append_df(source_df, mapping, fixed, is_5g=False):
                if source_df.empty:
                    return 0
                rows = []
                for _, r in source_df.iterrows():
                    rec = {h: "" for h in hdrs}
                    for m in mapping:
                        tgt = m["target"]
                        val = ""
                        for cand in m.get("source_candidates", []):
                            for sc in source_df.columns:
                                if normalizar_coluna(sc) == normalizar_coluna(cand):
                                    val = r.get(sc, "")
                                    break
                            if val:
                                break
                        if not val:
                            for cand in m.get("source_candidates", []):
                                if normalizar_coluna(cand) in normalizar_coluna(" ".join(source_df.columns)):
                                    val = r.get(cand, "")
                                    break
                        # ajuste Node NAME — remove primeiro caractere
                        if tgt == "Node NAME":
                            val = _first_char_trim(val)
                        if normalizar_coluna(tgt) in hdrs_norm:
                            rec[hdrs[hdrs_norm.index(normalizar_coluna(tgt))]] = val
                    for fk, fv in fixed.items():
                        if normalizar_coluna(fk) in hdrs_norm:
                            rec[hdrs[hdrs_norm.index(normalizar_coluna(fk))]] = fv
                    rows.append(rec)
                return _append_rows(ws_tpl, rows, hdrs)

            c4 = _append_df(df4g_est, mapping_4g, fixed_4g, is_5g=False)
            c5 = _append_df(df5g_est, mapping_5g, fixed_5g, is_5g=True)
            print(f"  Template_NL_4G_5G: +{c4 + c5} ({c4} 4G, {c5} 5G)")

        total_geral += c2 + c3 + c4 + c5

    # === Salvar arquivo ===
    try:
        wb.save(ARQUIVO_DESTINO)
        print(f"\n✅ Templates NL atualizados ({total_geral} registros adicionados).")
    except PermissionError:
        from tempfile import NamedTemporaryFile
        with NamedTemporaryFile(delete=False, suffix=".xlsx") as tmpf:
            tmp_path = tmpf.name
        wb.save(tmp_path)
        print(f"⚠️ Arquivo aberto no Excel — alterações salvas em: {tmp_path}")


def importar_resultado_vizinhas():
    print("IMPORTAR RESULTADO_VIZINHAS ===")
    origem = escolher_arquivo_entrada("Selecione o arquivo ORIGEM para importar na aba Resultado_Vizinhas")
    if not origem:
        print("⚠️ Nenhum arquivo selecionado.")
        return

    criar_backup_sobrescrever()

    try:
        wb_dest = load_workbook(ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro ao abrir arquivo destino: {e}")
        return

    if "Resultado_Vizinhas" not in wb_dest.sheetnames:
        print("⚠️ Aba 'Resultado_Vizinhas' não existe no arquivo destino.")
        return

    # Listar abas disponíveis no arquivo de origem
    abas_origem = listar_abas_xlsx(origem)
    if not abas_origem:
        print("⚠️ Nenhuma aba encontrada no arquivo de origem.")
        return

    print("Abas encontradas no arquivo origem:")
    for i, nome in enumerate(abas_origem, start=1):
        print(f"{i} - {nome}")

    try:
        opc = int(input("Digite o número da aba que deseja importar: ").strip())
        if opc < 1 or opc > len(abas_origem):
            print("⚠️ Opção inválida.")
            return
        aba_origem = abas_origem[opc - 1]
    except Exception:
        print("⚠️ Entrada inválida.")
        return

    # Ler aba selecionada
    try:
        df_origem = pd.read_excel(origem, sheet_name=aba_origem, dtype=str)
    except Exception as e:
        print(f"⚠️ Erro ao ler a aba '{aba_origem}' no arquivo origem: {e}")
        return

    if df_origem.empty:
        print(f"⚠️ A aba '{aba_origem}' está vazia.")
        return

    ws_dest = wb_dest["Resultado_Vizinhas"]
    _limpar_aba_preservar_header(ws_dest)

    # Cabeçalho destino + mapeamento por NOME (evita desalinhamento quando o
    # arquivo de origem mudar a ordem das colunas).
    dest_header = [str(c.value).strip() if c.value is not None else ""
                   for c in ws_dest[1]]
    src_lower = {str(c).strip().lower(): c for c in df_origem.columns}

    faltam = [c for c in df_origem.columns
              if str(c).strip().lower() not in {h.lower() for h in dest_header if h}]
    if faltam:
        print(f"  ℹ️ Colunas do arquivo ignoradas (não existem no destino): "
              f"{faltam[:5]}{'…' if len(faltam) > 5 else ''}")

    df_origem = df_origem.fillna("")
    for r_idx, (_, row) in enumerate(df_origem.iterrows(), start=2):
        for c_idx, h_dest in enumerate(dest_header, start=1):
            if not h_dest:
                continue
            src_col = src_lower.get(h_dest.lower())
            v = row.get(src_col, "") if src_col is not None else ""
            ws_dest.cell(row=r_idx, column=c_idx,
                         value="" if v is None else str(v))

    try:
        wb_dest.save(ARQUIVO_DESTINO)
        print(f"✅ Dados da aba '{aba_origem}' importados com sucesso "
              f"para Resultado_Vizinhas (mapeados por nome).")
    except Exception as e:
        print(f"⚠️ Erro ao salvar arquivo destino: {e}")

def criar_vizinhanças():
    print("\n=== CRIAR VIZINHANÇAS ===")
    elemento = input("👉 Digite o nome do elemento: ").strip()
    if not elemento:
        print("⚠️ Nenhum elemento informado.")
        return

    try:
        wb = load_workbook(ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro ao abrir arquivo destino: {e}")
        return

    df_vizinhas = _ler_sheet_df_safe(ARQUIVO_DESTINO, "Resultado_Vizinhas")
    if df_vizinhas.empty:
        print("⚠️ Aba Resultado_Vizinhas está vazia ou não encontrada.")
        return

    preencher_aba_4G_5G(elemento, df_vizinhas.copy(), wb)
    preencher_aba_5G_4G(elemento, df_vizinhas.copy(), wb)
    preencher_aba_5G_5G(elemento, df_vizinhas.copy(), wb)

    try:
        wb.save(ARQUIVO_DESTINO)
        print("\n✅ Vizinhanças criadas e salvas com sucesso.")
    except Exception as e:
        print(f"⚠️ Erro ao salvar arquivo destino: {e}")


def preencher_aba_4G_5G(elemento: str, df: pd.DataFrame, wb):
    print("🔄 Preenchendo aba 4G_5G...")
    aba = "4G_5G"
    if aba not in wb.sheetnames:
        print(f"⚠️ Aba {aba} não encontrada.")
        return

    df = df[
        (df["nodename(source)"].astype(str) == elemento) &
        (df["technology(source)"].astype(str) == "4G") &
        (df["technology(target)"].astype(str) == "5G")
    ]

    if df.empty:
        print("ℹ️ Nenhuma relação 4G→5G encontrada.")
        return

    estacao_ref = elemento[5:12]

    registros = []
    for _, row in df.iterrows():
        target_name = str(row.get("nodename(target)", ""))
        cosited = "1" if estacao_ref in target_name else ""

        registros.append([
            row.get("CellName(source)", ""),
            row.get("CellName(target)", ""),
            target_name,
            row.get("nodeid(target)", ""),
            "27",
            row.get("ci(target)", ""),
            "724",
            "5",
            row.get("tac(target)", ""),
            row.get("layername(target)", ""),
            row.get("physicallayercellidgroup(target)", ""),
            row.get("physicallayersubcellid(target)", ""),
            row.get("ip_nl_5g(target)", ""),
            cosited
        ])

    ws = wb[aba]
    _limpar_aba_preservar_header(ws)

    for r_idx, linha in enumerate(registros, start=2):
        for c_idx, val in enumerate(linha, start=1):
            ws.cell(row=r_idx, column=c_idx, value=val)

    print(f"✅ Aba {aba}: preenchida com {len(registros)} registros.")


def preencher_aba_5G_4G(elemento: str, df: pd.DataFrame, wb):
    print("🔄 Preenchendo aba 5G_4G...")
    aba = "5G_4G"
    if aba not in wb.sheetnames:
        print(f"⚠️ Aba {aba} não encontrada.")
        return

    df = df[
        (df["nodename(source)"].astype(str) == elemento) &
        (df["technology(source)"].astype(str) == "5G") &
        (df["technology(target)"].astype(str) == "4G")
    ]

    if df.empty:
        print("ℹ️ Nenhuma relação 5G→4G encontrada.")
        return

    estacao_ref = elemento[5:12]

    registros = []
    for _, row in df.iterrows():
        target_name = str(row.get("nodename(target)", ""))
        cosited = "1" if estacao_ref in target_name else ""

        registros.append([
            row.get("CellName(source)", ""),
            row.get("CellName(target)", ""),
            target_name,
            row.get("nodeid(target)", ""),
            row.get("ci(target)", ""),
            "724",
            "5",
            row.get("tac(target)", ""),
            row.get("layername(target)", ""),
            row.get("physicallayercellidgroup(target)", ""),
            row.get("physicallayersubcellid(target)", ""),
            cosited
        ])

    ws = wb[aba]
    _limpar_aba_preservar_header(ws)

    for r_idx, linha in enumerate(registros, start=2):
        for c_idx, val in enumerate(linha, start=1):
            ws.cell(row=r_idx, column=c_idx, value=val)

    print(f"✅ Aba {aba}: preenchida com {len(registros)} registros.")


def preencher_aba_5G_5G(elemento: str, df: pd.DataFrame, wb):
    print("🔄 Preenchendo aba 5G_5G...")
    aba = "5G_5G"
    if aba not in wb.sheetnames:
        print(f"⚠️ Aba {aba} não encontrada.")
        return

    df = df[
        (df["nodename(source)"].astype(str) == elemento) &
        (df["technology(source)"].astype(str) == "5G") &
        (df["technology(target)"].astype(str) == "5G")
    ]

    if df.empty:
        print("ℹ️ Nenhuma relação 5G→5G encontrada.")
        return

    registros = []
    for _, row in df.iterrows():
        registros.append([
            row.get("CellName(source)", ""),
            row.get("CellName(target)", ""),
            row.get("nodename(target)", ""),
            row.get("nodeid(target)", ""),
            "27",
            row.get("ci(target)", ""),
            "724",
            "5",
            row.get("layername(target)", ""),
            row.get("ip_nl_5g(target)", "")
        ])

    ws = wb[aba]
    _limpar_aba_preservar_header(ws)

    for r_idx, linha in enumerate(registros, start=2):
        for c_idx, val in enumerate(linha, start=1):
            ws.cell(row=r_idx, column=c_idx, value=val)

    # Remover relações internas (target_gnodeBName == elemento)
    max_row = ws.max_row
    col_target_name = 3  # coluna target_gnodeBName
    linhas_remover = []
    for r in range(2, max_row + 1):
        val = str(ws.cell(row=r, column=col_target_name).value or "")
        if val == elemento:
            linhas_remover.append(r)

    for r in reversed(linhas_remover):
        ws.delete_rows(r)

    print(f"✅ Aba {aba}: preenchida com {len(registros) - len(linhas_remover)} registros (removidas {len(linhas_remover)} internas).")

# ============================================================
# NOVO IMPORTADOR DE CGI (NOVO MODELO V2)
# ============================================================
def importar_cgi_novo_modelo():
    import pandas as pd, os, shutil
    from openpyxl import load_workbook
    import tkinter as tk
    from tkinter import filedialog
    from tempfile import NamedTemporaryFile

    print("\n=== IMPORTAR CGI (NOVO MODELO V2) ===")

    # Seleciona o arquivo de origem (Solicitação de CGI)
    root = tk.Tk(); root.withdraw()
    origem = filedialog.askopenfilename(
        title="Selecione o arquivo de Solicitação de CGI",
        filetypes=[("Excel files","*.xlsx *.xls")]
    )
    root.destroy()
    if not origem:
        print("⚠️ Nenhum arquivo selecionado.")
        return

    ARQUIVO_DESTINO = "RF_Plan_CGI.xlsx"
    ARQUIVO_TEMP = "RF_Plan_CGI_temp.xlsx"
    BACKUP_DESTINO = "RF_Plan_CGI_backup.xlsx"

    # ===== BACKUP TOLERANTE AO ARQUIVO ABERTO =====
    try:
        if os.path.exists(ARQUIVO_DESTINO):
            with open(ARQUIVO_DESTINO, "rb") as src, open(BACKUP_DESTINO, "wb") as dst:
                dst.write(src.read())
            print(f"🛡️ Backup criado: {BACKUP_DESTINO}")
    except Exception as e:
        print(f"⚠️ Falha ao criar backup: {e}")

    # ===== ABRE O ARQUIVO DESTINO MESMO SE ESTIVER ABERTO =====
    try:
        wb_dest = load_workbook(ARQUIVO_DESTINO)
    except PermissionError:
        print(f"⚠️ O arquivo {ARQUIVO_DESTINO} está aberto no Excel — criando cópia temporária.")
        with open(ARQUIVO_DESTINO, "rb") as src, NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
            tmp.write(src.read())
            tmp_path = tmp.name
        wb_dest = load_workbook(tmp_path)

    # ===== LÊ O ARQUIVO DE ORIGEM =====
    # Suporte a arquivos com MÚLTIPLAS abas (ex: checklist de COWs com
    # PROJETO, EQUIPAMENTOS, TRANSPORTE, CGIs...). Estratégia:
    #   1) Lê os nomes das abas
    #   2) Se houver 1 aba → usa direto
    #   3) Se houver várias → tenta encontrar a única que tem 'TECNOLOGIA'
    #   4) Se ainda ambíguo → pergunta ao usuário (na GUI vira diálogo de aba)
    try:
        xls_origem = pd.ExcelFile(origem)
        abas_origem = list(xls_origem.sheet_names)
    except Exception as e:
        print(f"⚠️ Erro ao abrir arquivo de origem: {e}")
        return

    def _le_aba(nome_aba):
        d = pd.read_excel(origem, sheet_name=nome_aba, dtype=str).fillna("")
        d.columns = [str(c).strip().upper() for c in d.columns]
        return d

    aba_escolhida = None
    df = None
    if len(abas_origem) == 1:
        aba_escolhida = abas_origem[0]
        df = _le_aba(aba_escolhida)
    else:
        # 1ª tentativa: detectar quais abas têm coluna TECNOLOGIA
        candidatas = []
        for aba in abas_origem:
            try:
                d = _le_aba(aba)
                if "TECNOLOGIA" in d.columns:
                    candidatas.append((aba, d))
            except Exception:
                continue

        if len(candidatas) == 1:
            aba_escolhida, df = candidatas[0]
            print(f"📑 Arquivo com {len(abas_origem)} abas — usando "
                  f"automaticamente '{aba_escolhida}' (tem coluna TECNOLOGIA).")
        else:
            # ambíguo: pergunta
            print(f"\n📑 Arquivo contém {len(abas_origem)} abas:")
            for i, nm in enumerate(abas_origem, start=1):
                marca = " ← TECNOLOGIA" if nm in {c[0] for c in candidatas} else ""
                print(f"  {i} - {nm}{marca}")
            try:
                opc = int(input(
                    "Digite o número da aba que deseja importar (CGI): "
                ).strip())
                if opc < 1 or opc > len(abas_origem):
                    print("⚠️ Opção inválida.")
                    return
                aba_escolhida = abas_origem[opc - 1]
                df = _le_aba(aba_escolhida)
            except Exception:
                print("⚠️ Entrada inválida.")
                return

    if df is None or df.empty:
        print(f"⚠️ Aba '{aba_escolhida}' vazia ou ilegível.")
        return

    if "TECNOLOGIA" not in df.columns:
        print(f"⚠️ Coluna 'TECNOLOGIA' não encontrada na aba '{aba_escolhida}'.")
        print(f"   Colunas disponíveis: {list(df.columns)[:10]}…")
        return

    print(f"📄 Lendo aba '{aba_escolhida}' ({len(df)} linhas, "
          f"{len(df.columns)} colunas).")

    # ===== MAPEAMENTOS =====
    # IMPORTANTE: as chaves abaixo são comparadas com o nome da COLUNA NO ARQUIVO
    # DESTINO usando normalizar_coluna() — então "BSC_DESTINO" e "BSC DESTINO"
    # batem da mesma forma.
    mapeamentos = {
        "2G": {"DATA_SOLICITACAO":"DT_SOLICITACAO","ATIVIDADE":"ATIVIDADE","VENDOR":"VENDOR_REDE",
               "REG":"REGIONAL","ESTACAO":"ESTACAO","BTS":"EQUIPAMENTO","CELULA":"CELULA",
               "BANDA":"BANDA","BSC DESTINO":"CONTROLADORA","LAC":"LAC","CI":"CI","CGI":"CGI",
               "DATA_ENTREGA":"DATA_CRIACAO"},
        "3G": {"DATA_SOLICITACAO":"DT_SOLICITACAO","ATIVIDADE":"ATIVIDADE","VENDOR":"VENDOR_REDE",
               "REG":"REGIONAL","ESTACAO":"ESTACAO","NODEB":"EQUIPAMENTO","CELULA":"CELULA",
               "BANDA":"BANDA","RNC_DESTINO":"CONTROLADORA","LAC_DESTINO":"LAC","CI_DESTINO":"CI",
               "CGI":"CGI","URA":"URA","RAC":"RAC","TAC":"TAC","DATA_ENTREGA":"DATA_CRIACAO"},
        "4G": {"DATA_SOLICITACAO":"DT_SOLICITACAO","ATIVIDADE":"ATIVIDADE","VENDOR":"VENDOR_REDE",
               "REG":"REGIONAL","ESTACAO":"ESTACAO","ENODEB":"EQUIPAMENTO","CELULA":"CELULA",
               "BANDA":"BANDA","CN":"CN","LAC_3G":"LAC","TAC":"TAC","CI":"CI","ENBID":"ENB_ID",
               "ECGI":"CGI","DATA_ENTREGA":"DATA_CRIACAO"},
        "5G": {"DATA_SOLICITACAO":"DT_SOLICITACAO","ATIVIDADE":"ATIVIDADE","VENDOR":"VENDOR_REDE",
               "REG":"REGIONAL","ESTACAO":"ESTACAO","GNODEB":"EQUIPAMENTO","CELULA":"CELULA",
               "BANDA":"BANDA","CN":"CN","TAC_4G":"TAC","TAC_NR":"NR_TAC","CI":"CI","GNBID":"GNB_ID",
               "GCGI":"CGI","DATA_ENTREGA":"DATA_CRIACAO"}
    }

    # ===== PREENCHIMENTO POR TECNOLOGIA =====
    for tecnologia, mapa in mapeamentos.items():
        df_filtrado = df[df["TECNOLOGIA"].str.upper() == tecnologia]
        if df_filtrado.empty:
            continue
        if tecnologia not in wb_dest.sheetnames:
            print(f"⚠️ Aba {tecnologia} não encontrada no destino.")
            continue

        ws = wb_dest[tecnologia]
        print(f"📄 Atualizando aba {tecnologia} com {len(df_filtrado)} registros...")

        # Mapeia as colunas e prepara o DataFrame final
        cols_dest = [c for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True)) if c]
        # Normaliza as chaves do mapa para tolerar diferenças de underscore/espaço
        # (ex.: aba destino tem "BSC DESTINO", mapa tem "BSC_DESTINO" — agora batem).
        mapa_norm = {normalizar_coluna(k): v for k, v in mapa.items()}
        df_final = pd.DataFrame(columns=cols_dest)
        for dest_col in cols_dest:
            src_col = mapa_norm.get(normalizar_coluna(dest_col))
            if src_col and src_col.upper() in df_filtrado.columns:
                df_final[dest_col] = df_filtrado[src_col.upper()].astype(str)
            else:
                df_final[dest_col] = ""

        # Encontra a última linha preenchida
        ultima_linha = ws.max_row + 1
        if ultima_linha < 2:
            ultima_linha = 2

        # Escreve os novos dados a partir da última linha
        for r_idx, row in enumerate(df_final.itertuples(index=False, name=None), start=ultima_linha):
            for c_idx, val in enumerate(row, start=1):
                ws.cell(row=r_idx, column=c_idx, value=val)

        print(f"✅ {len(df_final)} linhas adicionadas à aba {tecnologia}.")

    # ===== SALVA O RESULTADO =====
    try:
        wb_dest.save(ARQUIVO_TEMP)
        try:
            shutil.move(ARQUIVO_TEMP, ARQUIVO_DESTINO)
            print(f"\n💾 Alterações salvas em {ARQUIVO_DESTINO}.")
        except PermissionError:
            print(f"\n⚠️ O arquivo {ARQUIVO_DESTINO} está aberto.")
            print(f"As alterações foram salvas em {ARQUIVO_TEMP}.")
    except Exception as e:
        print(f"⚠️ Falha ao salvar arquivo destino: {e}")

# ============================================================
# GERAR SITES PARA FERRAMENTA DE VIZINHA
# ============================================================
# Controle de duplicidade
def gerar_chave_unica(row, tecnologia):
    """
    Gera chave única por setor + tecnologia
    """
    cell = str(
        row.get("CELULA") or
        row.get("CellName") or
        row.get("CELLNAME") or
        row.get("CI") or
        ""
    ).strip()

    node = str(
        row.get("NODEB") or
        row.get("ENODEB") or
        row.get("GNODEB") or
        ""
    ).strip()

    return f"{tecnologia}|{node}|{cell}"


def remover_primeiro_caractere(valor):
    if not valor:
        return ""
    valor = str(valor)
    return valor[1:] if len(valor) > 1 else valor

def gerar_sites_ferramenta_vizinha():

    print("\n=== GERAR SITES_FERRAMENTA_VIZINHA ===")

    estacoes_input = input(
        "👉 Digite a(s) estação(ões) (separadas por vírgula): "
    ).strip()

    if not estacoes_input:
        print("⚠️ Nenhuma estação informada.")
        return

    estacoes = [normalizar_coluna(e) for e in estacoes_input.split(",")]

    wb = load_workbook(ARQUIVO_DESTINO)
    ws = wb["Sites_Ferramenta_Vizinha"]

    # limpar tudo mantendo header
    headers = [c.value for c in ws[1]]
    _limpar_aba_preservar_header(ws)

    chaves_processadas = set()
    total = 0

    for tecnologia in ["3G", "4G", "5G"]:

        df = _ler_sheet_df_safe(ARQUIVO_DESTINO, tecnologia)
        if df.empty:
            continue

        for _, row in df.iterrows():

            est = normalizar_coluna(row.get("ESTACAO", ""))
            if est not in estacoes:
                continue

            chave = gerar_chave_unica(row, tecnologia)
            if chave in chaves_processadas:
                continue
            chaves_processadas.add(chave)

            rec = {h: "" for h in headers}

            # =====================
            # CAMPOS COMUNS
            # =====================
            rec["station_name"] = row.get("ESTACAO")
            rec["station_lat"] = row.get("LAT")
            rec["station_lon"] = row.get("LONG")
            rec["cell_name"] = row.get("CELULA", "")
            rec["station_status"] = "planned"

            ne = row.get("NODEB") or row.get("ENODEB") or row.get("GNODEB")
            rec["ne_name"] = remover_primeiro_caractere(ne)
            rec["ne_status"] = "planned"

            rec["cell_frequency"] = (
                row.get("DL UARFCN")
                or row.get("DL EARFCN")
                or row.get("SSB FREQ")
            )

            rec["cell_rat"] = tecnologia
            rec["cell_status"] = "planned"

            rec["sector_lat"] = row.get("LAT")
            rec["sector_lon"] = row.get("LONG")
            rec["sector_azimuth"] = row.get("AZ")
            rec["sector_beamwidth"] = "60"

            # =====================
            # 3G
            # =====================
            if tecnologia == "3G":
                rec["3G.mcc"] = "724"
                rec["3G.mnc"] = "5"
                rec["3G.lac"] = row.get("LAC_DESTINO")
                rec["3G.rac"] = row.get("RAC")
                rec["3G.sac"] = row.get("CI_DESTINO")
                rec["3G.cellid"] = row.get("CI_DESTINO")
                rec["3G.psc"] = row.get("PSC")
                rec["3G.cpichpower"] = row.get("CPICH")
                rec["3G.rncid"] = row.get("RNC ID")

            # =====================
            # 4G
            # =====================
            elif tecnologia == "4G":
                rec["4G.mcc"] = "724"
                rec["4G.mnc"] = "5"
                rec["4G.tac"] = row.get("TAC")
                rec["4G.enodebid"] = row.get("ENBID")
                rec["4G.cellid"] = row.get("CI")
                rec["4G.pci"] = row.get("PCI")
                rec["4G.freqband"] = row.get("FREQ BAND")
                rec["4G.bw"] = row.get("BW")

            # =====================
            # 5G
            # =====================
            elif tecnologia == "5G":
                rec["5G.mcc"] = "724"
                rec["5G.mnc"] = "5"
                rec["5G.nrtac"] = row.get("TAC_NR")
                rec["5G.gnodebid"] = row.get("GNBID")
                rec["5G.gnodebidlength"] = "27"
                rec["5G.cellid"] = row.get("CI")
                rec["5G.nrpci"] = row.get("PCI")
                rec["5G.bw"] = row.get("BW")
                rec["5G.subcarrierspacing"] = "30"
                rec["5G.ssb"] = row.get("SSB FREQ")
                rec["5G.x2ip"] = row.get("IP NL")

            ws.append([rec[h] for h in headers])
            total += 1

    wb.save(ARQUIVO_DESTINO)
    print(f"✅ Sites_Ferramenta_Vizinha gerado corretamente ({total} setores).")

def importar_resultado_vizinhas_3g():
    print("\n=== IMPORTAR RESULTADO VIZINHAS 3G ===")

    origem = escolher_arquivo_entrada(
        "Selecione o arquivo Excel com o Resultado de Vizinhas 3G"
    )
    if not origem:
        print("⚠️ Nenhum arquivo selecionado.")
        return

    try:
        wb_dest = load_workbook(ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro ao abrir arquivo destino: {e}")
        return

    aba_destino = "Resultado_Vizinhas_3G"
    if aba_destino not in wb_dest.sheetnames:
        print(f"⚠️ Aba '{aba_destino}' não encontrada no arquivo destino.")
        return

    # listar abas do arquivo origem
    abas_origem = listar_abas_xlsx(origem)
    if not abas_origem:
        print("⚠️ Nenhuma aba encontrada no arquivo de origem.")
        return

    print("\nAbas disponíveis no arquivo de origem:")
    for i, nome in enumerate(abas_origem, start=1):
        print(f"{i} - {nome}")

    try:
        opc = int(input("Digite o número da aba que deseja importar: ").strip())
        if opc < 1 or opc > len(abas_origem):
            print("⚠️ Opção inválida.")
            return
        aba_origem = abas_origem[opc - 1]
    except Exception:
        print("⚠️ Entrada inválida.")
        return

    # ler arquivo origem
    try:
        df_origem = pd.read_excel(origem, sheet_name=aba_origem, dtype=str)
    except Exception as e:
        print(f"⚠️ Erro ao ler a aba '{aba_origem}': {e}")
        return

    if df_origem.empty:
        print(f"⚠️ A aba '{aba_origem}' está vazia.")
        return

    ws_dest = wb_dest[aba_destino]

    # limpar aba destino mantendo cabeçalho
    _limpar_aba_preservar_header(ws_dest)

    # ⚠ Mapeamento POR NOME (não posição) — o arquivo origem pode mudar
    # a ordem das colunas; queremos colar pelo nome do header destino.
    dest_headers = [str(c.value).strip() if c.value is not None else ""
                    for c in ws_dest[1]]
    src_lower = {str(c).strip().lower(): c for c in df_origem.columns}

    faltam = [c for c in df_origem.columns
              if str(c).strip().lower() not in {h.lower() for h in dest_headers if h}]
    if faltam:
        print(f"  ℹ️ Colunas do arquivo ignoradas (não existem no destino): "
              f"{faltam[:5]}{'…' if len(faltam) > 5 else ''}")

    df_origem = df_origem.fillna("")
    for r_idx, (_, row) in enumerate(df_origem.iterrows(), start=2):
        for c_idx, h_dest in enumerate(dest_headers, start=1):
            if not h_dest:
                continue
            src_col = src_lower.get(h_dest.lower())
            v = row.get(src_col, "") if src_col is not None else ""
            ws_dest.cell(row=r_idx, column=c_idx,
                         value="" if v is None else str(v))

    try:
        wb_dest.save(ARQUIVO_DESTINO)
        print(f"✅ Resultado de Vizinhas 3G importado com sucesso "
              f"({len(df_origem)} linhas, mapeados por nome).")
    except Exception as e:
        print(f"⚠️ Erro ao salvar arquivo destino: {e}")

def preencher_3g_3g_por_resultado_vizinhas():
    print("\n=== PREENCHER ABA 3G_3G (a partir do Resultado_Vizinhas_3G) ===")

    try:
        wb = load_workbook(ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro ao abrir arquivo destino: {e}")
        return

    aba_origem = "Resultado_Vizinhas_3G"
    aba_destino = "3G_3G"

    if aba_origem not in wb.sheetnames:
        print(f"⚠️ Aba '{aba_origem}' não encontrada.")
        return

    if aba_destino not in wb.sheetnames:
        print(f"⚠️ Aba '{aba_destino}' não encontrada.")
        return

    # Ler origem
    df = _ler_sheet_df_safe(ARQUIVO_DESTINO, aba_origem)
    if df.empty:
        print("⚠️ Aba Resultado_Vizinhas_3G está vazia.")
        return

    # Validar colunas obrigatórias
    colunas_necessarias = ["source.cell_name", "target.cell_name"]
    for col in colunas_necessarias:
        if col not in df.columns:
            print(f"⚠️ Coluna obrigatória não encontrada: {col}")
            return

    ws_dest = wb[aba_destino]

    # Limpar aba destino mantendo cabeçalho
    _limpar_aba_preservar_header(ws_dest)

    # Cabeçalho destino
    dest_headers = [cell.value for cell in ws_dest[1]]

    try:
        idx_source = dest_headers.index("source_cellName")
        idx_target = dest_headers.index("target_cellName")
    except ValueError:
        print("⚠️ Cabeçalho da aba 3G_3G deve conter 'source_cellName' e 'target_cellName'.")
        return

    linhas = 0
    for _, row in df.iterrows():
        nova_linha = [""] * len(dest_headers)
        nova_linha[idx_source] = row.get("source.cell_name", "")
        nova_linha[idx_target] = row.get("target.cell_name", "")
        ws_dest.append(nova_linha)
        linhas += 1

    try:
        wb.save(ARQUIVO_DESTINO)
        print(f"✅ Aba 3G_3G preenchida com sucesso ({linhas} relações).")
    except Exception as e:
        print(f"⚠️ Erro ao salvar arquivo destino: {e}")

def importar_resultado_vizinhas_4g_4g():
    """Importa relações 4G↔4G (aba LTE-LTE do export Ericsson) para a aba
    Resultado_Vizinhas_4G_4G do RF_Plan_CGI. Usa mapeamento por NOME de
    coluna (tolerante a mudanças de ordem)."""
    print("\n=== IMPORTAR RESULTADO VIZINHAS 4G_4G (LTE-LTE) ===")

    origem = escolher_arquivo_entrada(
        "Selecione o arquivo Excel com o Resultado de Vizinhas 4G_4G (LTE-LTE)"
    )
    if not origem:
        print("⚠️ Nenhum arquivo selecionado.")
        return

    try:
        wb_dest = load_workbook(ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro ao abrir arquivo destino: {e}")
        return

    aba_destino = "Resultado_Vizinhas_4G_4G"
    if aba_destino not in wb_dest.sheetnames:
        print(f"⚠️ Aba '{aba_destino}' não encontrada no arquivo destino.")
        return

    abas_origem = listar_abas_xlsx(origem)
    if not abas_origem:
        print("⚠️ Nenhuma aba encontrada no arquivo de origem.")
        return

    print("\nAbas disponíveis no arquivo de origem:")
    for i, nome in enumerate(abas_origem, start=1):
        print(f"{i} - {nome}")

    try:
        opc = int(input("Digite o número da aba que deseja importar: ").strip())
        if opc < 1 or opc > len(abas_origem):
            print("⚠️ Opção inválida.")
            return
        aba_origem = abas_origem[opc - 1]
    except Exception:
        print("⚠️ Entrada inválida.")
        return

    try:
        df_origem = pd.read_excel(origem, sheet_name=aba_origem, dtype=str)
    except Exception as e:
        print(f"⚠️ Erro ao ler a aba '{aba_origem}': {e}")
        return

    if df_origem.empty:
        print(f"⚠️ A aba '{aba_origem}' está vazia.")
        return

    ws_dest = wb_dest[aba_destino]
    _limpar_aba_preservar_header(ws_dest)

    # Mapeamento POR NOME
    dest_headers = [str(c.value).strip() if c.value is not None else ""
                    for c in ws_dest[1]]
    src_lower = {str(c).strip().lower(): c for c in df_origem.columns}

    faltam = [c for c in df_origem.columns
              if str(c).strip().lower() not in {h.lower() for h in dest_headers if h}]
    if faltam:
        print(f"  ℹ️ Colunas do arquivo ignoradas (não existem no destino): "
              f"{faltam[:5]}{'…' if len(faltam) > 5 else ''}")

    df_origem = df_origem.fillna("")
    for r_idx, (_, row) in enumerate(df_origem.iterrows(), start=2):
        for c_idx, h_dest in enumerate(dest_headers, start=1):
            if not h_dest:
                continue
            src_col = src_lower.get(h_dest.lower())
            v = row.get(src_col, "") if src_col is not None else ""
            ws_dest.cell(row=r_idx, column=c_idx,
                         value="" if v is None else str(v))

    try:
        wb_dest.save(ARQUIVO_DESTINO)
        print(f"✅ Resultado de Vizinhas 4G_4G importado com sucesso "
              f"({len(df_origem)} linhas, mapeados por nome).")
    except Exception as e:
        print(f"⚠️ Erro ao salvar arquivo destino: {e}")


def importar_resultado_vizinhas_4g_5g():
    print("\n=== IMPORTAR RESULTADO VIZINHAS 4G_5G ===")

    origem = escolher_arquivo_entrada(
        "Selecione o arquivo Excel com o Resultado de Vizinhas 4G_5G"
    )
    if not origem:
        print("⚠️ Nenhum arquivo selecionado.")
        return

    try:
        wb_dest = load_workbook(ARQUIVO_DESTINO)
    except Exception as e:
        print(f"⚠️ Erro ao abrir arquivo destino: {e}")
        return

    aba_destino = "Resultado_Vizinhas_4G_5G"
    if aba_destino not in wb_dest.sheetnames:
        print(f"⚠️ Aba '{aba_destino}' não encontrada no arquivo destino.")
        return

    # listar abas do arquivo origem
    abas_origem = listar_abas_xlsx(origem)
    if not abas_origem:
        print("⚠️ Nenhuma aba encontrada no arquivo de origem.")
        return

    print("\nAbas disponíveis no arquivo de origem:")
    for i, nome in enumerate(abas_origem, start=1):
        print(f"{i} - {nome}")

    try:
        opc = int(input("Digite o número da aba que deseja importar: ").strip())
        if opc < 1 or opc > len(abas_origem):
            print("⚠️ Opção inválida.")
            return
        aba_origem = abas_origem[opc - 1]
    except Exception:
        print("⚠️ Entrada inválida.")
        return

    # ler arquivo origem
    try:
        df_origem = pd.read_excel(origem, sheet_name=aba_origem, dtype=str)
    except Exception as e:
        print(f"⚠️ Erro ao ler a aba '{aba_origem}': {e}")
        return

    if df_origem.empty:
        print(f"⚠️ A aba '{aba_origem}' está vazia.")
        return

    ws_dest = wb_dest[aba_destino]

    # limpar aba destino mantendo cabeçalho
    _limpar_aba_preservar_header(ws_dest)

    # ⚠ Mapeamento POR NOME (não posição) — mesma proteção do 5G.
    dest_headers = [str(c.value).strip() if c.value is not None else ""
                    for c in ws_dest[1]]
    src_lower = {str(c).strip().lower(): c for c in df_origem.columns}

    faltam = [c for c in df_origem.columns
              if str(c).strip().lower() not in {h.lower() for h in dest_headers if h}]
    if faltam:
        print(f"  ℹ️ Colunas do arquivo ignoradas (não existem no destino): "
              f"{faltam[:5]}{'…' if len(faltam) > 5 else ''}")

    df_origem = df_origem.fillna("")
    for r_idx, (_, row) in enumerate(df_origem.iterrows(), start=2):
        for c_idx, h_dest in enumerate(dest_headers, start=1):
            if not h_dest:
                continue
            src_col = src_lower.get(h_dest.lower())
            v = row.get(src_col, "") if src_col is not None else ""
            ws_dest.cell(row=r_idx, column=c_idx,
                         value="" if v is None else str(v))

    try:
        wb_dest.save(ARQUIVO_DESTINO)
        print(f"✅ Resultado de Vizinhas 4G_5G importado com sucesso "
              f"({len(df_origem)} linhas, mapeados por nome).")
    except Exception as e:
        print(f"⚠️ Erro ao salvar arquivo destino: {e}")

def preencher_4g_5g_new():
    print("\n=== GERAR 4G_5G_NEW (FILTRO POR SOURCE.NE_NAME) ===")

    elemento = input("👉 Digite o nome do elemento (source.ne_name): ").strip()
    if not elemento:
        print("⚠️ Nenhum elemento informado.")
        return

    # 1️⃣ Ler aba de origem
    df_all = _ler_sheet_df_safe(ARQUIVO_DESTINO, "Resultado_Vizinhas_4G_5G")
    if df_all.empty:
        print("⚠️ Aba Resultado_Vizinhas_4G_5G vazia.")
        return

    # 2️⃣ FILTRO CORRETO (APENAS PRIMEIRA COLUNA / SOURCE)
    df = df_all[
        df_all["source.ne_name"].astype(str) == elemento
    ].copy()

    if df.empty:
        print(f"⚠️ Nenhuma relação encontrada para source.ne_name = {elemento}.")
        return

    # 3️⃣ Abrir workbook e aba destino
    wb = load_workbook(ARQUIVO_DESTINO)
    ws = wb["4G_5G_NEW"]
    _limpar_aba_preservar_header(ws)

    headers = [c.value for c in ws[1]]

    def idx(col):
        return headers.index(col)

    linhas_criadas = 0

    # 4️⃣ Processar SOMENTE registros filtrados
    for _, r in df.iterrows():
        source_ne = str(r.get("source.ne_name", ""))
        target_ne = str(r.get("target.ne_name", ""))

        # estação = remover 3 primeiros caracteres
        source_site = source_ne[3:]
        target_site = target_ne[3:]

        # cositedCell
        cosited = "1" if source_site == target_site else ""

        linha = [""] * len(headers)

        linha[idx("source_cellName")] = r.get("source.cell_name", "")
        linha[idx("target_cellName")] = r.get("target.cell_name", "")
        linha[idx("target_gnodeBName")] = target_ne
        linha[idx("target_gnodeBId")] = r.get("target.gnodebid", "")
        linha[idx("target_gNBIdLength")] = "27"
        linha[idx("target_localCellId")] = r.get("target.cellid", "")
        linha[idx("target_mcc")] = "724"
        linha[idx("target_mnc")] = "5"
        linha[idx("target_nRTAC")] = r.get("target.nrtac", "")
        linha[idx("target_arfcnValueGUtranDl")] = r.get("target.ssb", "")
        linha[idx("target_physicalLayerCellIdGroup")] = r.get("target.physicalLayerCellIdGroup", "")
        linha[idx("target_physicalLayerSubCellId")] = r.get("target.physicalLayerSubCellId", "")

        # tratamento do x2ip (remover após "/")
        x2ip = str(r.get("target.x2ip", ""))
        linha[idx("target_x2Ip")] = x2ip.split("/")[0] if x2ip else ""

        linha[idx("cositedCell")] = cosited

        ws.append(linha)
        linhas_criadas += 1

    wb.save(ARQUIVO_DESTINO)
    print(f"✅ Aba 4G_5G_NEW preenchida com {linhas_criadas} registros para {elemento}.")

def importar_vizinhas_5g():
    print("\n=== IMPORTAR EXPORT VIZINHAS 5G ===")

    origem = escolher_arquivo_entrada(
        "Selecione o arquivo de export de vizinhas 5G"
    )
    if not origem:
        print("⚠️ Arquivo não selecionado.")
        return

    xls = pd.ExcelFile(origem)
    if len(xls.sheet_names) < 3:
        print("❌ O arquivo deve conter 3 abas.")
        return

    mapeamento = {
        1: "Resultado_Vizinhas_5G_4G",
        2: "Resultado_Vizinhas_5G_5G",
    }

    wb = load_workbook(ARQUIVO_DESTINO)

    for idx, aba_destino in mapeamento.items():
        df = pd.read_excel(origem, sheet_name=idx, dtype=str)

        if aba_destino not in wb.sheetnames:
            print(f"❌ Aba {aba_destino} não existe.")
            continue

        ws = wb[aba_destino]
        _limpar_aba_preservar_header(ws)

        for row in df.itertuples(index=False, name=None):
            ws.append(list(row))

        print(f"✅ {aba_destino} importada ({len(df)} linhas).")

    wb.save(ARQUIVO_DESTINO)

    preencher_5g_4g_new()
    preencher_5g_5g_new()

def preencher_5g_4g_new():
    print("\n=== GERAR 5G_4G_NEW (FILTRO POR SOURCE.NE_NAME) ===")

    elemento = input("👉 Digite o nome do elemento (source.ne_name): ").strip()
    if not elemento:
        print("⚠️ Nenhum elemento informado.")
        return

    # 1️⃣ Ler aba de origem
    df_all = _ler_sheet_df_safe(ARQUIVO_DESTINO, "Resultado_Vizinhas_5G_4G")
    if df_all.empty:
        print("⚠️ Aba Resultado_Vizinhas_5G_4G vazia.")
        return

    # 2️⃣ FILTRO CORRETO (APENAS SOURCE)
    df = df_all[
        df_all["source.ne_name"].astype(str) == elemento
    ].copy()

    if df.empty:
        print(f"⚠️ Nenhuma relação encontrada para source.ne_name = {elemento}.")
        return

    # 3️⃣ Abrir workbook e aba destino
    wb = load_workbook(ARQUIVO_DESTINO)
    ws = wb["5G_4G_NEW"]
    _limpar_aba_preservar_header(ws)

    headers = [c.value for c in ws[1]]

    def idx(col):
        return headers.index(col)

    linhas_criadas = 0

    # 4️⃣ Processar SOMENTE registros filtrados
    for _, r in df.iterrows():
        source_ne = str(r.get("source.ne_name", ""))
        target_ne = str(r.get("target.ne_name", ""))

        # estação = remover 3 primeiros caracteres
        source_site = source_ne[3:]
        target_site = target_ne[3:]

        cosited = "1" if source_site == target_site else ""

        linha = [""] * len(headers)

        linha[idx("source_cellName")] = r.get("source.cell_name", "")
        linha[idx("target_cellName")] = r.get("target.cell_name", "")
        linha[idx("target_enodeBName")] = target_ne
        linha[idx("target_enodeBId")] = r.get("target.enodebid", "")
        linha[idx("target_cellId")] = r.get("target.cellid", "")
        linha[idx("target_mcc")] = "724"
        linha[idx("target_mnc")] = "5"
        linha[idx("target_tac")] = r.get("target.tac", "")
        linha[idx("target_earfcnDl")] = r.get("target.cell_frequency", "")
        linha[idx("target_physicalLayerCellIdGroup")] = r.get("target.physicalLayerCellIdGroup", "")
        linha[idx("target_physicalLayerSubCellId")] = r.get("target.physicalLayerSubCellId", "")
        linha[idx("cositedCell")] = cosited

        ws.append(linha)
        linhas_criadas += 1

    wb.save(ARQUIVO_DESTINO)
    print(f"✅ Aba 5G_4G_NEW preenchida com {linhas_criadas} registros para {elemento}.")
def preencher_5g_5g_new():
    print("\n=== GERAR 5G_5G_NEW (FILTRO POR SOURCE.NE_NAME) ===")

    elemento = input("👉 Digite o nome do elemento (source.ne_name): ").strip()
    if not elemento:
        print("⚠️ Nenhum elemento informado.")
        return

    # 1️⃣ Ler origem
    df_all = _ler_sheet_df_safe(ARQUIVO_DESTINO, "Resultado_Vizinhas_5G_5G")
    if df_all.empty:
        print("⚠️ Aba Resultado_Vizinhas_5G_5G vazia.")
        return

    # 2️⃣ FILTRO OBRIGATÓRIO
    df = df_all[
        df_all["source.ne_name"].astype(str) == elemento
    ].copy()

    if df.empty:
        print(f"⚠️ Nenhuma relação encontrada para {elemento}.")
        return

    wb = load_workbook(ARQUIVO_DESTINO)
    ws = wb["5G_5G_NEW"]
    _limpar_aba_preservar_header(ws)

    headers = [c.value for c in ws[1]]

    def idx(col):
        return headers.index(col)

    linhas = 0

    for _, r in df.iterrows():
        source_ne = str(r.get("source.ne_name", ""))
        target_ne = str(r.get("target.ne_name", ""))

        # remover 3 primeiros caracteres
        source_site = source_ne[3:]
        target_site = target_ne[3:]

        # ❗ regra: mesma estação NÃO entra
        if source_site == target_site:
            continue

        # tratar X2 IP
        x2ip = str(r.get("target.x2ip", ""))
        if "/" in x2ip:
            x2ip = x2ip.split("/")[0]

        linha = [""] * len(headers)

        linha[idx("source_cellName")] = r.get("source.cell_name", "")
        linha[idx("target_cellName")] = r.get("target.cell_name", "")
        linha[idx("target_gnodeBName")] = target_ne
        linha[idx("target_gnodeBId")] = r.get("target.gnodebid", "")
        linha[idx("target_localCellId")] = r.get("target.cellid", "")
        linha[idx("target_mcc")] = "724"
        linha[idx("target_mnc")] = "5"
        linha[idx("target_arfcnValueGUtranDl")] = r.get("target.ssb", "")
        linha[idx("target_x2Ip")] = x2ip

        ws.append(linha)
        linhas += 1

    wb.save(ARQUIVO_DESTINO)
    print(f"✅ Aba 5G_5G_NEW preenchida com {linhas} registros para {elemento}.")


# ----------------------------
# MENU
# ----------------------------
def menu():
    while True:
        print("\n=======================================")
        print("RF_Plan_CGI - Menu")
        print("=======================================\n")
        print("1 - Importar CGI (arquivo origem)")
        print("2 - Exportar CGI (1 estação - até coluna V)")
        print("3 - Exportar CGI (múltiplas estações - até coluna V)")
        print("4 - Exportar Plano Completo (múltiplas estações - todas colunas)")
        print("5 - Remover CGI (por estação)")
        print("6 - Gerar Scripting (1 estação)")
        print("7 - Gerar Scripting (múltiplas estações)")
        print("8 - Preencher Templates NL (para 1 estação)")
        print("9 - Importar Resultado_Vizinhas (arquivo externo)")
        print("10 - Criar vizinhanças")
        print("11 - Importar CGI (Novo Modelo)")
        print("12 - Preencher Templates NL (múltiplas estações)")
        print("13 - Gerar Sites Ferramenta Vizinha (3G / 4G / 5G)")
        print("14 - Importar Vizinhas 3G")
        print("15 - Gerar Vizinhas 3G")
        print("16 - Importar Vizinhas 4G_5G")
        print("17 - Gerar Vizinhas 4G_5G")
        print("18 - Importar Vizinhas 5G_4G e 5G_5G")
        print("19 - Importar Vizinhas 4G_4G (LTE-LTE)")
        print("0 - Sair")
        opc = input("\n👉 Digite a opção: ").strip()
        if opc == "1":
            importar_cgi()
        elif opc == "2":
            exportar_cgi_single()
        elif opc == "3":
            exportar_cgi_multiple()
        elif opc == "4":
            exportar_plano_completo_multiple()
        elif opc == "5":
            remover_cgi()
        elif opc == "6":
            gerar_scripting_single()
        elif opc == "7":
            gerar_scripting_multi()
        elif opc == "8":
            preencher_template_nl()
        elif opc == "9":
            importar_resultado_vizinhas()
        elif opc == "10":
            criar_vizinhanças()
        elif opc == "11":
            importar_cgi_novo_modelo()
        elif opc == "12":
            preencher_templates_nl_multiplas()
        elif opc == "13":
            gerar_sites_ferramenta_vizinha()
        elif opc == "14":
            importar_resultado_vizinhas_3g()
        elif opc == "15":
            preencher_3g_3g_por_resultado_vizinhas()
        elif opc == "16":
            importar_resultado_vizinhas_4g_5g()
        elif opc == "17":
            preencher_4g_5g_new()
        elif opc == "18":
            importar_vizinhas_5g()
        elif opc == "19":
            importar_resultado_vizinhas_4g_4g()
        elif opc == "0":
            print("👋 Saindo...")
            break
        else:
            print("⚠️ Opção inválida, tente novamente.")


if __name__ == "__main__":
    try:
        tk.Tk().withdraw()
    except Exception:
        pass
    print("Iniciando atualizar_rf_plan.py")
    menu()
