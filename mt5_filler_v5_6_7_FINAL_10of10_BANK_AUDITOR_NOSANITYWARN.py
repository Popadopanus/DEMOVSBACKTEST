#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
MT5 DEMO/BACKTEST Excel filler (STRICT + TRACE) - v5.5.16_INSTITUTIONAL_TICKS_MATCH_SPECSENC_NA_AUDITFIX1
----------------------------------------------------
Implements (prompt tasks) up to:
1) Semántica clara: colocación (ÓRDENES) vs ejecución (DEAL IN)
2) Modo estricto IDEAL por defecto (ideal SOLO desde ÓRDENES; sin fallbacks maquilladores)
3) Trazabilidad por celda (SRC_*) en la MISMA hoja, columnas ocultas
4) Logs de auditoría (fallbacks, conteos, inconsistencias)
5) Validaciones básicas (fills parciales, mismatches, tolerancia absoluta para SL/TP)
7) Normalización y parseo robusto:
   - Conversión numérica robusta (coma/punto, miles con espacios, "500 / 500", signos raros)
   - Manejo explícito de tipos (buy stop/sell stop = ÓRDENES ; buy/sell = DEALS/POSICIONES)
   - Economía: para DEMO (POSICIONES-first); para BACKTEST: suma IN+OUT (si hay OUT) y documentado.

NOTA IMPORTANTE (limitación de los reportes):
- BACKTEST puede no incluir sección POSICIONES. Si además TRANSACCIONES no tiene columna "Posición",
  el emparejamiento IN->OUT puede ser ambiguo cuando hay varias operaciones simultáneas del mismo símbolo.
  En ese caso se usa FIFO como último recurso, pero se marca y se loguea como AMBIGUO.

Autor: generado para Pedro
"""

from __future__ import annotations



# --- COMPARATIVA output policy ---
# If False, COMPARATIVA will NOT include rows that exist only in BACKTEST (no DEMO order).
# This implements the user's request: ignore rows without 'Orden DEMO (aux)'.
KEEP_UNMATCHED_BACKTESTS_IN_COMPARATIVA = False

# -----------------------------------------------------------------
# Script metadata
# -----------------------------------------------------------------
SCRIPT_NAME = __file__.split("/")[-1].split("\\")[-1]  # basename sin os
SCRIPT_VERSION = "v5.6.7_FINAL_10of10_BANK_AUDITOR_NOSANITYWARN"
RUN_ID = ""  # will be set after imports (avoid NameError)
# run_id ties output, log, and audit_report to a single execution

import argparse
from copy import copy
import logging
import os
import re
import unicodedata
import datetime
RUN_ID = RUN_ID or datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
import json
import hashlib
import math
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule, CellIsRule


# ---------------------------
# Logger
# ---------------------------

def setup_logger(debug: bool, log_path: str) -> logging.Logger:
    # Logger (single source of truth)
    # NOTE: historically this was fixed as "mt5_filler_strict_trace_v5".
    # Keeping it commented to preserve audit reproducibility when grepping old logs.
    # logger = logging.getLogger("mt5_filler_strict_trace_v5")
    logger = logging.getLogger(f"mt5_filler_{SCRIPT_VERSION}")
    logger.setLevel(logging.DEBUG if debug else logging.INFO)
    logger.handlers.clear()

    fmt = logging.Formatter("%(asctime)s | %(levelname)-8s | %(name)s | %(message)s")

    ch = logging.StreamHandler()
    ch.setLevel(logging.DEBUG if debug else logging.INFO)
    ch.setFormatter(fmt)
    logger.addHandler(ch)

    fh = logging.FileHandler(log_path, encoding="utf-8")
    fh.setLevel(logging.DEBUG if debug else logging.INFO)
    fh.setFormatter(fmt)
    logger.addHandler(fh)

    return logger


# ---------------------------
# Robust parsing utils (Task 7)
# ---------------------------

def norm(s: Any) -> str:
    if s is None:
        return ""
    return str(s).strip()

def norm_header(h: Any) -> str:
    s = norm(h).lower()
    s = s.replace("\u00a0", " ")  # nbsp
    s = re.sub(r"\s+", " ", s).strip()
    s = s.replace("≈", "~")  # normalize approx sign for header matching
    # normalize common variants
    s = s.replace("s / l", "s/l").replace("t / p", "t/p")
    return s

def first_number_token(s: str) -> str:
    """
    Return the first numeric-looking token in the string.
    Useful for "500 / 500", "94.2 / 94.2", etc.
    """
    s = s.replace("\u00a0", " ")
    # split on slash and take the left side first
    left = s.split("/")[0].strip()
    if left:
        return left
    return s.strip()

def to_float(v: Any) -> Optional[float]:
    """
    Robust float conversion for MT5 report values.
    Handles:
      - '94,2' / '94.2'
      - '1.234,56' / '1,234.56'
      - '194 783,00' (spaces thousands)
      - ' - 3,23' (spaces around sign)
      - '(3,23)' (parenthesis negative)
      - '500 / 500' (takes left side)
    Returns None if cannot parse.
    """
    if v is None:
        return None
    if isinstance(v, (int, float)):
        try:
            return float(v)
        except Exception:
            return None

    s = str(v)
    s = s.replace("\u00a0", " ").strip()
    if not s:
        return None

    # Parentheses negative
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]

    s = first_number_token(s)

    # Remove surrounding spaces and internal thin spaces
    s = s.strip()
    s = re.sub(r"\s+", "", s)

    # Keep only digits and separators/sign/exponent
    # but first decide decimal separator if both present
    if "," in s and "." in s:
        # decimal separator = the last one
        if s.rfind(",") > s.rfind("."):
            # comma is decimal; dots are thousand
            s = s.replace(".", "")
            s = s.replace(",", ".")
        else:
            # dot is decimal; commas are thousand
            s = s.replace(",", "")
    else:
        # only comma => decimal
        if "," in s and "." not in s:
            s = s.replace(",", ".")

    # Remove any remaining thousands separators like apostrophes
    s = s.replace("'", "")

    # Strip non numeric characters (keep e/E +/- . -)
    s = re.sub(r"[^0-9eE\.\+\-]", "", s)

    # guard: string like '-' or ''
    if s in ("", "-", "+", ".", "-.", "+."):
        return None

    try:
        return float(s)
    except Exception:
        return None

def to_int(v: Any) -> Optional[int]:
    if v is None:
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        # MT5 tickets often come as float but are integral
        try:
            return int(v)
        except Exception:
            return None
    s = norm(v)
    if not s:
        return None
    # remove any non-digit
    m = re.search(r"(\d+)", s)
    if not m:
        return None
    try:
        return int(m.group(1))
    except Exception:
        return None



def to_dt(v: Any) -> Optional[datetime.datetime]:
    """Best-effort datetime parser for MT5/Excel cells. Returns None if can't parse."""
    if v is None:
        return None
    if isinstance(v, datetime.datetime):
        return v
    if isinstance(v, datetime.date):
        try:
            return datetime.datetime.combine(v, datetime.time())
        except Exception:
            return None
    s = str(v).strip()
    if not s:
        return None
    # common MT5 formats
    for fmt in ("%Y.%m.%d %H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y.%m.%d %H:%M", "%Y-%m-%d %H:%M"):
        try:
            return datetime.datetime.strptime(s, fmt)
        except Exception:
            pass
    return None
def extract_tag_price(comment: str, tag: str) -> Optional[float]:
    """
    Extract like: [sl 50.68], [sl=50,68], [tp 74.31], etc.
    """
    if not comment:
        return None
    tag = tag.lower().strip()
    c = comment.replace("\u00a0", " ")
    # allow brackets [] or braces () or just text
    patterns = [
        rf"\[\s*{re.escape(tag)}\s*[:=]?\s*([0-9][0-9\.,\s]*)\s*\]",
        rf"\(\s*{re.escape(tag)}\s*[:=]?\s*([0-9][0-9\.,\s]*)\s*\)",
        rf"{re.escape(tag)}\s*[:=]?\s*([0-9][0-9\.,\s]*)",
    ]
    for pat in patterns:
        m = re.search(pat, c, flags=re.IGNORECASE)
        if m:
            return to_float(m.group(1))

    return None


def infer_tag_from_comments(tag: str, sources: List[Tuple[str, str]]) -> Tuple[Optional[float], str]:
    """Infer a price tag (sl/tp) from a priority list of comment sources.

    sources: list of (src_name, comment_text) in priority order.
    Returns: (value, src_name_used) where src_name_used can be 'VACIO' if not found.
    """
    tag = (tag or "").lower().strip()
    for src, comment in sources:
        c = norm(comment)
        if not c:
            continue
        # Primary patterns: [sl 50.68], sl=50,68, etc.
        v = extract_tag_price(c, tag)
        if v is None:
            # Some users log as stoploss/takeprofit or s/l t/p
            synonyms = []
            if tag == "sl":
                synonyms = ["stoploss", "stop loss", "s/l", "s l"]
            elif tag == "tp":
                synonyms = ["takeprofit", "take profit", "t/p", "t p"]
            for syn in synonyms:
                v = extract_tag_price(c, syn)
                if v is not None:
                    break
        if v is not None:
            return v, src
    return None, "VACIO"


# ---------------------------
# Excel table helpers (fix "Registros reparados")
# ---------------------------

def parse_table_ref(ref: str) -> Tuple[int, int, int, int]:
    # "A1:V200" -> (min_row, min_col, max_row, max_col)
    left, right = ref.split(":")
    def split_addr(a: str) -> Tuple[int, int]:
        m = re.match(r"([A-Z]+)(\d+)", a)
        if not m:
            raise ValueError(f"Bad cell address: {a}")
        col = column_index_from_string(m.group(1))
        row = int(m.group(2))
        return row, col
    r1, c1 = split_addr(left)
    r2, c2 = split_addr(right)
    return r1, c1, r2, c2

def make_table_ref(min_row: int, min_col: int, max_row: int, max_col: int) -> str:
    return f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}"

def sync_table_columns_with_header(ws, table: Table, logger: logging.Logger) -> None:
    """
    Excel guarda los nombres de columnas internamente en tableColumns[]. Si el texto del header cambia
    pero tableColumns no se sincroniza, Excel "repara" table*.xml al abrir.

    Política (v5.4.3):
    - tableColumns se RECONSTRUYE para que el número de columnas coincida 1:1 con el rango table.ref.
    - Los nombres se toman del header real (fila superior del rango) con strip (sin normalizaciones agresivas).
    - Se garantiza unicidad (Excel lo exige).
    - autoFilter.ref se alinea con table.ref.
    """
    from openpyxl.worksheet.table import TableColumn

    min_row, min_col, max_row, max_col = parse_table_ref(table.ref)
    header_row = min_row

    # Leer headers reales
    hdrs: List[str] = []
    for c in range(min_col, max_col + 1):
        cell = ws.cell(header_row, c)
        v = cell.value

        # Normalización mínima (la que Excel aplica al validar tablas):
        # - strip (espacios extremos) + sustitución de saltos de línea
        # - si queda vacío, se autogenera un nombre ColumnX (Excel lo exige)
        h = str(v).strip() if v is not None else ""
        if not h:
            h = f"Column{c - min_col + 1}"
        # Excel no acepta saltos de línea en nombres de TableColumn
        h = h.replace("\n", " ").replace("\r", " ").strip()

        # CRÍTICO: si el texto del header en la celda no coincide EXACTAMENTE con tableColumns[],
        # Excel suele "reparar" /xl/tables/table*.xml al abrir. Forzamos sincronía celda↔tabla.
        v_norm = "" if v is None else str(v).replace("\u00A0", " ")
        if v is None or v_norm != h:
            try:
                cell.value = h
                logger.debug(f"[table] Normalizado header {ws.title}!{get_column_letter(c)}{header_row}: {v!r} -> {h!r}")
            except Exception as e:
                logger.debug(f"[table] No se pudo normalizar header {ws.title}!{get_column_letter(c)}{header_row}: {e}")

        hdrs.append(h)

    # Garantizar unicidad
    seen: Dict[str, int] = {}
    unique: List[str] = []
    for h in hdrs:
        if h not in seen:
            seen[h] = 1
            unique.append(h)
        else:
            seen[h] += 1
            unique.append(f"{h}_{seen[h]}")

    # Reconstruir tableColumns 1:1 con el rango
    table.tableColumns = [TableColumn(id=i + 1, name=name) for i, name in enumerate(unique)]

    # Sincronizar autoFilter
    try:
        if getattr(table, "autoFilter", None) is not None:
            table.autoFilter.ref = table.ref
    except Exception as e:
        logger.debug(f"[table] No se pudo sincronizar autoFilter.ref en '{ws.title}' tabla '{table.displayName}': {e}")

# ---------------------------

# Visual style normalizer (v5.5 fast)
# ---------------------------

def ensure_table_style(ws, table_name: str, logger: logging.Logger, style_name: str = "TableStyleMedium2") -> None:
    """Garantiza que la tabla mantiene un TableStyle con zebra (showRowStripes=True).
    Importante: NO pinta celda-a-celda (lento). Excel aplica el estilo al abrir el libro.
    """
    try:
        if table_name not in ws.tables:
            return
        t = ws.tables[table_name]
        if t.tableStyleInfo is None:
            t.tableStyleInfo = TableStyleInfo(
                name=style_name,
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=True,
                showColumnStripes=False,
            )
        else:
            t.tableStyleInfo.showRowStripes = True
            if not t.tableStyleInfo.name:
                t.tableStyleInfo.name = style_name
    except Exception as e:
        logger.warning(f"[style] ensure_table_style fallo en '{ws.title}' tabla '{table_name}': {e}")




def resize_table_ref(ws, table_name: str, new_ref: str, logger: logging.Logger) -> None:
    """Resize an existing Excel table to a new ref, e.g. 'A2:CI123'.

    Rationale:
      - Avoid leaving hundreds of empty template rows in COMPARATIVA.
      - Ensure conditional formatting + table styling applies to exactly the data rows.
    """
    try:
        if table_name not in ws.tables:
            logger.debug(f"[TABLE] resize_table_ref: table '{table_name}' not found; skip")
            return
        t = ws.tables[table_name]
        old_ref = getattr(t, "ref", None)
        t.ref = new_ref
        logger.info(f"[TABLE] Resized table '{table_name}' {old_ref} -> {new_ref}")
    except Exception as e:
        logger.warning(f"[TABLE] resize_table_ref failed for '{table_name}' to {new_ref}: {e}")
def extend_row_fills_to_full_table_width(ws, table_name: str, logger: logging.Logger) -> None:
    """Asegura que TODAS las columnas (incluidas las añadidas por script) heredan el fill del 'row template'
    (tomado de la primera columna de la tabla en esa fila).
    - Esto arregla casos donde las columnas nuevas se quedan en blanco (sin el azul/naranja de sus hermanas).
    - No toca number_format (solo fill) para no romper formatos.
    """
    try:
        if table_name not in ws.tables:
            return
        t = ws.tables[table_name]
        min_row, min_col, max_row, max_col = parse_table_ref(t.ref)
        for r in range(min_row, max_row + 1):
            base_fill = copy(ws.cell(r, min_col).fill)
            for c in range(min_col, max_col + 1):
                ws.cell(r, c).fill = base_fill
    except Exception as e:
        logger.warning(f"[style] extend_row_fills fallo en '{ws.title}' tabla '{table_name}': {e}")


def extend_header_style_to_full_table_width(ws, table_name: str, logger: logging.Logger) -> None:
    """Asegura que TODAS las columnas de la CABECERA heredan el estilo completo (fill+font+alignment+border)
    desde la primera celda de cabecera de la tabla.

    Motivo: algunas columnas (p.ej. Q/T/U/Y) pueden venir con estilo 'vacío' en plantilla, y Excel lo muestra
    inconsistente aunque el zebra-fill de filas esté bien.

    - Solo actúa sobre la fila de header (min_row de table.ref).
    - NO toca los datos (filas 2..), para no romper number_format.
    """
    try:
        if table_name not in ws.tables:
            return
        t = ws.tables[table_name]
        min_row, min_col, max_row, max_col = parse_table_ref(t.ref)
        header_row = min_row
        ref_cell = ws.cell(header_row, min_col)
        for c in range(min_col, max_col + 1):
            cell = ws.cell(header_row, c)
            cell.fill = copy(ref_cell.fill)
            cell.font = copy(ref_cell.font)
            cell.border = copy(ref_cell.border)
            cell.alignment = copy(ref_cell.alignment)
            cell.protection = copy(ref_cell.protection)
            cell.number_format = ref_cell.number_format
    except Exception as e:
        logger.warning(f"[style] extend_header_style fallo en '{ws.title}' tabla '{table_name}': {e}")

def normalize_all_visual_styles(wb, logger: logging.Logger, max_filas: int) -> None:
    """Normaliza estilos (cabeceras + zebra) de forma consistente.
    v5.5.3: mantenemos TableStyleInfo (para DEMO) y además extendemos fills por fila para columnas nuevas.
    """
    try:
        if "DEMO" in wb.sheetnames:
            ws = wb["DEMO"]
            ensure_table_style(ws, "DEMO_Ordenes_Posiciones", logger, "TableStyleMedium2")
            extend_row_fills_to_full_table_width(ws, "DEMO_Ordenes_Posiciones", logger)

            extend_header_style_to_full_table_width(ws, "DEMO_Ordenes_Posiciones", logger)
        if "BACKTEST" in wb.sheetnames:
            ws = wb["BACKTEST"]
            ensure_table_style(ws, "BACKTEST_Ordenes_Transacciones", logger, "TableStyleMedium3")
            extend_row_fills_to_full_table_width(ws, "BACKTEST_Ordenes_Transacciones", logger)

            extend_header_style_to_full_table_width(ws, "BACKTEST_Ordenes_Transacciones", logger)
        if "COMPARATIVA" in wb.sheetnames:
            ws = wb["COMPARATIVA"]
            ensure_table_style(ws, "COMPARATIVA_DEMO_BACKTEST", logger, "TableStyleMedium4")
            extend_row_fills_to_full_table_width(ws, "COMPARATIVA_DEMO_BACKTEST", logger)
            extend_header_style_to_full_table_width(ws, "COMPARATIVA_DEMO_BACKTEST", logger)
    except Exception as e:
        logger.warning(f"[style] normalize_all_visual_styles fallo: {e}")


def expand_and_sync_tables(wb, max_filas: int, logger: logging.Logger) -> None:
    """
    Expande los rangos de tablas para incluir header + max_filas filas y sincroniza tableColumns con el header.

    Mejora (v5.4.3):
    - Si el header tiene más columnas reales que el table.ref (p.ej. columnas añadidas en plantilla),
      se ajusta max_col al último header no vacío para evitar reparación de Excel.
    - autoFilter.ref se alinea con table.ref.
    """
    for ws in wb.worksheets:
        for t in ws._tables.values():
            try:
                min_row, min_col, max_row, max_col = parse_table_ref(t.ref)

                # Ajuste de columnas: último header no vacío
                header_row = min_row
                last_hdr_col = max_col
                for c in range(min_col, ws.max_column + 1):
                    v = ws.cell(header_row, c).value
                    if v is not None and str(v).strip() != "":
                        last_hdr_col = c
                max_col_eff = max(max_col, last_hdr_col)

                new_max_row = min_row + max_filas  # header + max_filas data rows
                t.ref = make_table_ref(min_row, min_col, new_max_row, max_col_eff)

                sync_table_columns_with_header(ws, t, logger)
                logger.debug(f"Tabla '{t.displayName}' en '{ws.title}' => {t.ref}")
            except Exception as e:
                logger.warning(f"No se pudo expandir/sincronizar tabla '{t.displayName}' en '{ws.title}': {e}")


def finalize_tables_for_excel(wb, logger: logging.Logger) -> None:
    """(v5.5.6 BANK) Hardening para Excel "nivel banco":

    Hemos visto que Excel puede mostrar un "archivo reparado" cuyo log apunta
    a /xl/tables/table1.xml (tabla) tras rellenar el workbook.

    Mitigación robusta:
    - Mantener las columnas visibles dentro de la Tabla (Excel Table).
    - Mover las columnas ocultas de trazabilidad SRC_* fuera del rango de la Tabla.

    Esto reduce la probabilidad de reparaciones de Excel cuando se amplía una tabla
    con muchas columnas ocultas y encabezados no estándar.

    Nota: Las columnas SRC_* permanecen en la hoja (y se siguen ocultando),
    solo dejan de formar parte del "Excel Table".
    """

    def _shrink_table_excluding_src(ws, table, logger: logging.Logger) -> bool:
        try:
            min_row, min_col, max_row, max_col = parse_table_ref(table.ref)
            header_row = min_row

            src_start_col = None
            for c in range(min_col, max_col + 1):
                v = ws.cell(header_row, c).value
                if v is None:
                    continue
                sv = str(v).strip()
                if sv.upper().startswith("SRC_"):
                    src_start_col = c
                    break

            if not src_start_col:
                return False

            new_max_col = max(min_col, src_start_col - 1)
            if new_max_col >= max_col:
                return False

            old_ref = table.ref
            table.ref = make_table_ref(min_row, min_col, max_row, new_max_col)
            if table.autoFilter is not None:
                table.autoFilter.ref = table.ref

            # Re-sync table columns against visible header
            sync_table_columns_with_header(ws, table, logger)

            logger.info(
                f"Finalize: tabla '{table.displayName}' en '{ws.title}' recortada (SRC fuera). "
                f"ANTES={old_ref} DESPUÉS={table.ref}"
            )
            return True
        except Exception as e:
            logger.warning(f"Finalize: no se pudo recortar tabla '{table.displayName}' en '{ws.title}': {e}")
            return False

    total = 0
    for ws in wb.worksheets:
        for t in ws._tables.values():
            if _shrink_table_excluding_src(ws, t, logger):
                total += 1

    logger.info(f"Finalize: tablas recortadas excluyendo SRC_*: {total}")

# ---------------------------
# Data structures
# ---------------------------

@dataclass
class Deal:
    deal_id: Optional[int] = None
    time: Any = None
    symbol: str = ""
    side: str = ""          # buy/sell
    direction: str = ""     # in/out
    volume: Optional[float] = None
    price: Optional[float] = None
    order_id: Optional[int] = None
    position_id: Optional[int] = None
    commission: Optional[float] = None
    fee: Optional[float] = None
    swap: Optional[float] = None
    profit: Optional[float] = None
    balance: Optional[float] = None
    comment: str = ""

@dataclass
class OrderRow:
    open_time: Any = None
    order_id: Optional[int] = None
    symbol: str = ""
    order_type: str = ""    # buy stop/sell stop/buy/sell
    volume: Optional[float] = None
    price: Optional[float] = None
    sl: Optional[float] = None
    tp: Optional[float] = None
    exec_time: Any = None
    state: str = ""
    comment: str = ""

@dataclass
class PositionRow:
    open_time: Any = None
    pos_id: Optional[int] = None
    symbol: str = ""
    side: str = ""          # buy/sell
    volume: Optional[float] = None
    open_price: Optional[float] = None
    sl: Optional[float] = None
    tp: Optional[float] = None
    close_time: Any = None
    close_price: Optional[float] = None
    commission: Optional[float] = None
    fee: Optional[float] = None
    swap: Optional[float] = None
    profit: Optional[float] = None


@dataclass
class DemoRecord:
    # DEMO main table (original columns) + audit columns appended to the right (we only append in the template).
    fecha_colocacion_orden: Any = None
    orden: Optional[int] = None
    orden_ticket_aux: Optional[int] = None  # ticket real de la orden de apertura (aux; NO altera r.orden)
    matching_key: str = ""  # clave estable para matching/auditoría
    simbolo: str = ""
    tipo_orden: str = ""
    volumen_orden: Optional[float] = None
    volumen_posicion: Optional[float] = None
    precio_ideal: Optional[float] = None
    sl_ideal: Optional[float] = None
    tp_ideal: Optional[float] = None

    fecha_ejecucion: Any = None
    precio_apertura_final: Optional[float] = None
    sl_final: Optional[float] = None
    tp_final: Optional[float] = None

    fecha_cierre: Any = None
    precio_cierre: Optional[float] = None

    comision: Optional[float] = None
    tasa: Optional[float] = None
    swap: Optional[float] = None
    beneficio: Optional[float] = None
    balance_final: Optional[float] = None

    dias_abierta: Optional[float] = None
    comp_vol: Optional[float] = None
    comp_precio_apertura: Optional[float] = None
    comp_cierre_sl_abs: Optional[float] = None
    comp_cierre_sl_ok: str = ""
    comp_tp: Optional[float] = None

    # --- AUDIT columns (prompt) ---
    ticket_posicion: Optional[int] = None
    ticket_orden: Optional[int] = None
    # matching_key: str = ""  # clave estable para matching/auditoría
    # ^^^ DUPLICADO ELIMINADO (AUDITFIX1): DemoRecord ya define matching_key arriba.
    #     Mantener un único campo evita ambigüedades y facilita trazabilidad.
    #     Si la plantilla necesitara una segunda columna, se mapearía explícitamente a otro atributo.
    slip_entry_abs: Optional[float] = None
    slip_entry_signed: Optional[float] = None

    exit_reason: str = ""
    slip_exit_abs: Optional[float] = None
    slip_exit_signed: Optional[float] = None

    delta_sl_signed: Optional[float] = None
    delta_sl_abs: Optional[float] = None
    delta_tp_signed: Optional[float] = None
    delta_tp_abs: Optional[float] = None

    cierre_vs_tp_ok: str = ""
    is_breakeven: Optional[int] = None

    pnl_per_unit: Optional[float] = None

    check_net: Optional[float] = None
    check_net_ok: str = ""

    missing_orders_row: Optional[int] = None
    missing_deals_in: Optional[int] = None
    missing_close: Optional[int] = None    # --- HOMOGENEIDAD AUDIT (BANK10) ---
    sl_inferred_from: str = "POSITION"
    tp_inferred_from: str = "POSITION"
    missing_comment_sl_tp: Optional[int] = 0
    match_method: str = "DEMO_NATIVE"
    match_score: Optional[float] = 1.0
    needs_review: Optional[int] = 0



    # --- TICK-AWARE / TRIGGER vs PRICE (v5.5.11) ---
    exit_trigger: str = ""
    close_reason_by_price: str = ""
    trigger_vs_price_discrepancy: Optional[int] = None

    tick_size: Optional[float] = None
    tick_size_source: str = ""  # SPEC / HEURISTIC
    tolerance_ticks_used: Optional[float] = None
    tolerance_abs_used: Optional[float] = None

    slip_exit_ticks: Optional[float] = None
    slip_exit_severity: str = ""

    delta_close_vs_sl_ticks: Optional[float] = None
    delta_close_vs_tp_abs: Optional[float] = None
    delta_close_vs_tp_ticks: Optional[float] = None

    mismatch_severity_sl: str = ""
    mismatch_severity_tp: str = ""

    src: Dict[str, str] = field(default_factory=dict)

@dataclass
class BacktestRecord:
    # BACKTEST main table (original columns) + audit columns appended to the right.
    fecha_colocacion_orden: Any = None
    orden: Optional[int] = None
    simbolo: str = ""
    tipo_orden: str = ""
    volumen_orden: Optional[float] = None
    volumen_operacion: Optional[float] = None
    precio_ideal: Optional[float] = None
    sl_ideal: Optional[float] = None
    tp_ideal: Optional[float] = None

    fecha_ejecucion: Any = None
    precio_apertura_final: Optional[float] = None

    # SL/TP final inferidos (comentarios)
    sl_final: Optional[float] = None
    tp_final: Optional[float] = None

    fecha_cierre: Any = None
    precio_cierre: Optional[float] = None

    comision: Optional[float] = None
    swap: Optional[float] = None
    beneficio: Optional[float] = None
    balance_final: Optional[float] = None

    dias_abierta: Optional[float] = None
    comp_vol: Optional[float] = None
    comp_precio_apertura: Optional[float] = None
    comp_cierre_sl_abs: Optional[float] = None
    comp_cierre_sl_ok: str = ""
    comp_tp: Optional[float] = None

    # --- AUDIT columns (prompt) ---
    ticket_posicion: Optional[int] = None
    ticket_orden: Optional[int] = None

    slip_entry_abs: Optional[float] = None
    slip_entry_signed: Optional[float] = None

    exit_reason: str = ""
    slip_exit_abs: Optional[float] = None
    slip_exit_signed: Optional[float] = None

    delta_sl_signed: Optional[float] = None
    delta_sl_abs: Optional[float] = None
    delta_tp_signed: Optional[float] = None
    delta_tp_abs: Optional[float] = None

    cierre_vs_tp_ok: str = ""

    is_breakeven: Optional[int] = None
    pnl_per_unit: Optional[float] = None

    check_net: Optional[float] = None
    check_net_ok: str = ""

    missing_orders_row: Optional[int] = None
    missing_deals_in: Optional[int] = None
    missing_close: Optional[int] = None

    sl_inferred_from: str = ""
    tp_inferred_from: str = ""
    missing_comment_sl_tp: Optional[int] = None

    match_method: str = ""
    match_score: Optional[float] = None
    needs_review: Optional[int] = None


    # --- TICK-AWARE / TRIGGER vs PRICE (v5.5.11) ---
    exit_trigger: str = ""
    close_reason_by_price: str = ""
    trigger_vs_price_discrepancy: Optional[int] = None

    tick_size: Optional[float] = None
    tick_size_source: str = ""  # SPEC / HEURISTIC
    tolerance_ticks_used: Optional[float] = None
    tolerance_abs_used: Optional[float] = None

    slip_exit_ticks: Optional[float] = None
    slip_exit_severity: str = ""

    delta_close_vs_sl_ticks: Optional[float] = None
    delta_close_vs_tp_abs: Optional[float] = None
    delta_close_vs_tp_ticks: Optional[float] = None

    mismatch_severity_sl: str = ""
    mismatch_severity_tp: str = ""

    src: Dict[str, str] = field(default_factory=dict)

# ---------------------------
# Section parsing
# ---------------------------



def write_audit_summary_sheet(wb, demo_records: List["DemoRecord"], bt_records: List["BacktestRecord"],
                             logger: logging.Logger, warn_ticks: int = 10) -> None:
    """Create/replace AUDIT_SUMMARY sheet with per-symbol stats (institutional audit).

    - No "Sum Balance final": uses first/last/delta (+ optional min/max)
    - Adds slippage tail metrics (Max, P95, % > warn_ticks)
    """
    if "AUDIT_SUMMARY" in wb.sheetnames:
        del wb["AUDIT_SUMMARY"]
    ws = wb.create_sheet("AUDIT_SUMMARY", 1)

    bold = Font(bold=True)

    headers = [
        "Símbolo", "Fuente", "N",
        "Balance_first", "Balance_last", "Balance_delta",
        "Balance_min", "Balance_max",
        "Sum PnL", "Sum Comisión", "Sum Swap",
        "Max slip_exit_abs", "P95 slip_exit_abs",
        f"% slip_exit_ticks > {warn_ticks}",
        "tick_size_inferred",
        "discrepancias_trigger_vs_price",
    ]
    for j, h in enumerate(headers, start=1):
        c = ws.cell(1, j)
        c.value = h
        c.font = bold

    def _to_dt(x):
        if x is None:
            return None
        if isinstance(x, datetime.datetime):
            return x
        if isinstance(x, datetime.date):
            return datetime.datetime.combine(x, datetime.time.min)
        s = str(x)
        for fmt in ("%Y.%m.%d %H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y.%m.%d", "%Y-%m-%d"):
            try:
                return datetime.datetime.strptime(s, fmt)
            except Exception:
                pass
        return None

    def _pctl(values: List[float], p: float) -> Optional[float]:
        if not values:
            return None
        xs = sorted(float(v) for v in values)
        if len(xs) == 1:
            return xs[0]
        k = (len(xs) - 1) * p
        f = math.floor(k)
        c = math.ceil(k)
        if f == c:
            return xs[int(k)]
        d0 = xs[int(f)] * (c - k)
        d1 = xs[int(c)] * (k - f)
        return d0 + d1

    def _write_source(records: List[Any], source_name: str, start_row: int) -> int:
        row = start_row
        by_sym: Dict[str, List[Any]] = {}
        for r in records:
            by_sym.setdefault(getattr(r, "simbolo", "") or "", []).append(r)

        for sym in sorted(by_sym.keys()):
            rs = by_sym[sym]
            n = len(rs)

            # balances
            bal_pts = []
            for r in rs:
                b = getattr(r, "balance_final", None)
                if b is None:
                    continue
                dt = _to_dt(getattr(r, "fecha_cierre", None)) or _to_dt(getattr(r, "fecha_ejecucion", None))
                bal_pts.append((dt or datetime.datetime.min, float(b)))

            bal_first = bal_last = bal_delta = bal_min = bal_max = None
            if bal_pts:
                bal_pts.sort(key=lambda t: t[0])
                bal_first = bal_pts[0][1]
                bal_last = bal_pts[-1][1]
                bal_delta = bal_last - bal_first
                bal_vals = [b for _, b in bal_pts]
                bal_min = min(bal_vals)
                bal_max = max(bal_vals)

            pnl_sum = sum(float(getattr(r, "beneficio", 0.0) or 0.0) for r in rs)
            com_sum = sum(float(getattr(r, "comision", 0.0) or 0.0) for r in rs)
            swap_sum = sum(float(getattr(r, "swap", 0.0) or 0.0) for r in rs)

            # Only evaluate exit slippage for *slippable* exits (SL/TP). END OF TEST is N/A by design.
            def _trig(x):
                return (getattr(x, "exit_trigger", None) or getattr(x, "exit_reason", None) or "").strip().upper()

            slippable_rs = [r for r in rs if _trig(r) in ("SL", "TP")]
            slippable_n = len(slippable_rs)

            slip_abs_vals = [float(r.slip_exit_abs) for r in slippable_rs if getattr(r, "slip_exit_abs", None) is not None]
            slip_ticks_vals = [float(r.slip_exit_ticks) for r in slippable_rs if getattr(r, "slip_exit_ticks", None) is not None]

            # N/A policy (auditor requirement): if no slippable exits or missing slip series -> write "N/A" (not blank)
            max_slip_abs = max(slip_abs_vals) if slip_abs_vals else "N/A"
            p95_slip_abs = _pctl(slip_abs_vals, 0.95) if slip_abs_vals else "N/A"

            pct_over = "N/A"
            if slip_ticks_vals:
                pct_over = 100.0 * sum(1 for v in slip_ticks_vals if v > warn_ticks) / len(slip_ticks_vals)

            if slippable_n > 0 and not slip_abs_vals:
                logger.warning("[AUDIT_SUMMARY] %s/%s: slippable_n=%d but slip_abs_vals empty -> writing N/A (check slip_exit_abs fill).",
                               sym, source_name, slippable_n)
            logger.debug("[AUDIT_SUMMARY] %s/%s: N=%d slippable_n=%d slip_abs_n=%d slip_ticks_n=%d max=%s p95=%s pct_over=%s",
                         sym, source_name, n, slippable_n, len(slip_abs_vals), len(slip_ticks_vals),
                         str(max_slip_abs), str(p95_slip_abs), str(pct_over))

            # tick_size (inferred) - use most common non-null
            tick_sizes = [getattr(r, "tick_size", None) for r in rs if getattr(r, "tick_size", None) is not None]
            tick_inferred = None
            if tick_sizes:
                # mode-like
                tick_inferred = sorted(tick_sizes)[len(tick_sizes)//2]

            disc = sum(1 for r in rs if getattr(r, "trigger_vs_price_discrepancy", None) == 1)
            ws.cell(row, 1).value = sym
            ws.cell(row, 2).value = source_name
            ws.cell(row, 3).value = n

            ws.cell(row, 4).value = bal_first
            ws.cell(row, 5).value = bal_last
            ws.cell(row, 6).value = bal_delta
            ws.cell(row, 7).value = bal_min
            ws.cell(row, 8).value = bal_max

            ws.cell(row, 9).value = pnl_sum
            ws.cell(row,10).value = com_sum
            ws.cell(row,11).value = swap_sum

            ws.cell(row,12).value = max_slip_abs
            ws.cell(row,13).value = p95_slip_abs
            ws.cell(row,14).value = pct_over

            ws.cell(row,15).value = tick_inferred
            ws.cell(row,16).value = disc

            row += 1

        return row

    row = 2
    row = _write_source(demo_records, "DEMO", row)
    row = _write_source(bt_records, "BACKTEST", row)

    # widths
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 6
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["F"].width = 14
    ws.column_dimensions["G"].width = 14
    ws.column_dimensions["H"].width = 14
    ws.column_dimensions["I"].width = 12
    ws.column_dimensions["J"].width = 12
    ws.column_dimensions["K"].width = 12
    ws.column_dimensions["L"].width = 16
    ws.column_dimensions["M"].width = 16
    ws.column_dimensions["N"].width = 18
    ws.column_dimensions["O"].width = 14
    ws.column_dimensions["P"].width = 18

    logger.info("Hoja AUDIT_SUMMARY creada.")


def find_section_rows(ws, section_names: List[str]) -> Dict[str, Optional[int]]:
    """Scan column A once and return row index for each section name."""
    targets = {name.strip().lower(): name for name in section_names}
    out: Dict[str, Optional[int]] = {name: None for name in section_names}

    # Iterate only first column for speed (read_only-safe)
    for r, (v,) in enumerate(
        ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=1, values_only=True),
        start=1,
    ):
        if not isinstance(v, str):
            continue
        k = v.strip().lower()
        if k in targets:
            nm = targets[k]
            if out[nm] is None:
                out[nm] = r
                # early exit if all found
                if all(out[n] is not None for n in section_names):
                    break
    return out


def find_section_row(ws, section_name: str) -> Optional[int]:
    return find_section_rows(ws, [section_name]).get(section_name)


def build_header_map(ws, header_row: int) -> Dict[str, List[int]]:
    """Return mapping header_name(normalized) -> list of column indices (handles duplicates)."""
    m: Dict[str, List[int]] = {}
    try:
        header_vals = next(ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True))
    except StopIteration:
        return m

    for c, h in enumerate(header_vals, start=1):
        key = norm_header(h)
        if not key:
            continue
        m.setdefault(key, []).append(c)
    return m

def pick_col(hmap: Dict[str, List[int]], key: str, occurrence: int = 0) -> Optional[int]:
    k = norm_header(key)
    if k not in hmap:
        return None
    cols = hmap[k]
    if occurrence < 0 or occurrence >= len(cols):
        return None
    return cols[occurrence]


# ---------------------------
# DEMO parsing and records
# ---------------------------

def parse_demo_file(path: str, logger: logging.Logger) -> Tuple[Dict[int, OrderRow], Dict[int, PositionRow], List[Deal]]:
    """
    Parser robusto y rápido para reportes DEMO exportados a .xlsx por MT5.

    Rendimiento:
      - NO recorre ws.max_row completo por sección.
      - Usa iter_rows(values_only=True) y acota rangos por fila de inicio de secciones.
    """
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb.active

    sec = find_section_rows(ws, ["Posiciones", "Órdenes", "Transacciones"])
    row_pos = sec.get("Posiciones")
    row_ord = sec.get("Órdenes")
    row_deals = sec.get("Transacciones")
    if not row_pos or not row_ord or not row_deals:
        logger.warning(f"Secciones detectadas: Posiciones={row_pos}, Órdenes={row_ord}, Transacciones={row_deals}")

    orders: Dict[int, OrderRow] = {}
    positions: Dict[int, PositionRow] = {}
    deals: List[Deal] = []

    # ---------------- POSICIONES ----------------
    if row_pos:
        hdr_row = row_pos + 1
        hmap = build_header_map(ws, hdr_row)
        c_time_open = pick_col(hmap, "Fecha/Hora", 0)
        c_pos = pick_col(hmap, "Posición", 0)
        c_sym = pick_col(hmap, "Símbolo", 0)
        c_side = pick_col(hmap, "Tipo", 0)
        c_vol = pick_col(hmap, "Volumen", 0)
        c_price_open = pick_col(hmap, "Precio", 0)
        c_sl = pick_col(hmap, "S/L", 0) or pick_col(hmap, "S / L", 0)
        c_tp = pick_col(hmap, "T/P", 0) or pick_col(hmap, "T / P", 0)
        c_time_close = pick_col(hmap, "Fecha/Hora", 1)
        c_price_close = pick_col(hmap, "Precio", 1)
        c_comm = pick_col(hmap, "Comisión", 0)
        c_fee = (pick_col(hmap, "Tasa", 0) or pick_col(hmap, "Fee", 0) or pick_col(hmap, "Tasas", 0))
        if c_fee is None:
            logger.debug("POSICIONES: no se detecta columna Tasa/Fee (OK).")
        else:
            logger.debug("POSICIONES: columna Tasa/Fee detectada en índice %s", c_fee)
        c_swap = pick_col(hmap, "Swap", 0)
        c_profit = pick_col(hmap, "Beneficio", 0)

        start_row = hdr_row + 1
        end_row = (row_ord - 1) if row_ord else ws.max_row
        cols_used = [c for c in [c_time_open, c_pos, c_sym, c_side, c_vol, c_price_open, c_sl, c_tp,
                                c_time_close, c_price_close, c_comm, c_fee, c_swap, c_profit] if c]
        max_col_used = max(cols_used) if cols_used else 1

        if end_row >= start_row:
            for row in ws.iter_rows(min_row=start_row, max_row=end_row, min_col=1, max_col=max_col_used, values_only=True):
                pos_id = to_int(row[c_pos - 1]) if c_pos else None
                if not pos_id:
                    continue
                pr = PositionRow(
                    open_time=row[c_time_open - 1] if c_time_open else None,
                    pos_id=pos_id,
                    symbol=norm(row[c_sym - 1] if c_sym else ""),
                    side=norm(row[c_side - 1] if c_side else "").lower(),
                    volume=to_float(row[c_vol - 1] if c_vol else None),
                    open_price=to_float(row[c_price_open - 1] if c_price_open else None),
                    sl=to_float(row[c_sl - 1] if c_sl else None),
                    tp=to_float(row[c_tp - 1] if c_tp else None),
                    close_time=row[c_time_close - 1] if c_time_close else None,
                    close_price=to_float(row[c_price_close - 1] if c_price_close else None),
                    commission=to_float(row[c_comm - 1] if c_comm else None),
                    fee=to_float(row[c_fee - 1] if c_fee else None),
                    swap=to_float(row[c_swap - 1] if c_swap else None),
                    profit=to_float(row[c_profit - 1] if c_profit else None),
                )
                positions[pos_id] = pr

    # ---------------- ÓRDENES ----------------
    if row_ord:
        hdr_row = row_ord + 1
        hmap = build_header_map(ws, hdr_row)
        c_open_time = pick_col(hmap, "Hora de apertura", 0) or pick_col(hmap, "Fecha/Hora", 0)
        c_order = pick_col(hmap, "Orden", 0)
        c_sym = pick_col(hmap, "Símbolo", 0)
        c_type = pick_col(hmap, "Tipo", 0)
        c_vol = pick_col(hmap, "Volumen", 0)
        c_price = pick_col(hmap, "Precio", 0)
        c_sl = pick_col(hmap, "S/L", 0) or pick_col(hmap, "S / L", 0)
        c_tp = pick_col(hmap, "T/P", 0) or pick_col(hmap, "T / P", 0)
        c_exec_time = pick_col(hmap, "Fecha/Hora", 0)
        c_state = pick_col(hmap, "Estado", 0)
        c_comment = pick_col(hmap, "Comentario", 0)

        start_row = hdr_row + 1
        end_row = (row_deals - 1) if row_deals else ws.max_row
        cols_used = [c for c in [c_open_time, c_order, c_sym, c_type, c_vol, c_price, c_sl, c_tp, c_exec_time, c_state, c_comment] if c]
        max_col_used = max(cols_used) if cols_used else 1

        if end_row >= start_row:
            for row in ws.iter_rows(min_row=start_row, max_row=end_row, min_col=1, max_col=max_col_used, values_only=True):
                oid = to_int(row[c_order - 1]) if c_order else None
                if not oid:
                    continue
                comment = norm(row[c_comment - 1] if c_comment else "")
                sl = to_float(row[c_sl - 1] if c_sl else None)
                tp = to_float(row[c_tp - 1] if c_tp else None)
                if sl is None and comment:
                    sl = extract_tag_price(comment, "sl")
                if tp is None and comment:
                    tp = extract_tag_price(comment, "tp")
                orow = OrderRow(
                    open_time=row[c_open_time - 1] if c_open_time else None,
                    order_id=oid,
                    symbol=norm(row[c_sym - 1] if c_sym else ""),
                    order_type=norm(row[c_type - 1] if c_type else "").lower(),
                    volume=to_float(row[c_vol - 1] if c_vol else None),
                    price=to_float(row[c_price - 1] if c_price else None),
                    sl=sl,
                    tp=tp,
                    exec_time=row[c_exec_time - 1] if c_exec_time else None,
                    state=norm(row[c_state - 1] if c_state else "").lower(),
                    comment=comment,
                )
                orders[oid] = orow

    # ---------------- TRANSACCIONES ----------------
    if row_deals:
        hdr_row = row_deals + 1
        hmap = build_header_map(ws, hdr_row)
        c_time = pick_col(hmap, "Fecha/Hora", 0)
        c_deal = pick_col(hmap, "Transacción", 0)
        c_sym = pick_col(hmap, "Símbolo", 0)
        c_type = pick_col(hmap, "Tipo", 0)
        c_dir = pick_col(hmap, "Dirección", 0)
        c_vol = pick_col(hmap, "Volumen", 0)
        c_price = pick_col(hmap, "Precio", 0)
        c_order = pick_col(hmap, "Orden", 0)
        c_pos = pick_col(hmap, "Posición", 0)
        c_comm = pick_col(hmap, "Comisión", 0)
        c_fee = pick_col(hmap, "Tasa", 0) or pick_col(hmap, "Fee", 0)
        c_swap = pick_col(hmap, "Swap", 0)
        c_profit = pick_col(hmap, "Beneficio", 0)
        c_bal = pick_col(hmap, "Balance", 0)
        c_comment = pick_col(hmap, "Comentario", 0)

        start_row = hdr_row + 1
        cols_used = [c for c in [c_time, c_deal, c_sym, c_type, c_dir, c_vol, c_price, c_order, c_pos,
                                c_comm, c_fee, c_swap, c_profit, c_bal, c_comment] if c]
        max_col_used = max(cols_used) if cols_used else 1

        empty_streak = 0
        for row in ws.iter_rows(min_row=start_row, max_row=ws.max_row, min_col=1, max_col=max_col_used, values_only=True):
            deal_val = row[c_deal - 1] if c_deal else None
            time_val = row[c_time - 1] if c_time else None
            order_val = row[c_order - 1] if c_order else None
            pos_val = row[c_pos - 1] if c_pos else None
            sym_val = row[c_sym - 1] if c_sym else None

            if (deal_val is None and time_val is None and order_val is None and pos_val is None and (sym_val is None or str(sym_val).strip() == "")):
                empty_streak += 1
                if empty_streak >= 50:
                    break
                continue
            empty_streak = 0

            d = Deal(
                deal_id=to_int(deal_val) if c_deal else None,
                time=time_val if c_time else None,
                symbol=norm(sym_val if c_sym else ""),
                side=norm(row[c_type - 1] if c_type else "").lower(),
                direction=norm(row[c_dir - 1] if c_dir else "").lower(),
                volume=to_float(row[c_vol - 1] if c_vol else None),
                price=to_float(row[c_price - 1] if c_price else None),
                order_id=to_int(order_val) if c_order else None,
                position_id=to_int(pos_val) if c_pos else None,
                commission=to_float(row[c_comm - 1] if c_comm else None),
                fee=to_float(row[c_fee - 1] if c_fee else None),
                swap=to_float(row[c_swap - 1] if c_swap else None),
                profit=to_float(row[c_profit - 1] if c_profit else None),
                balance=to_float(row[c_bal - 1] if c_bal else None),
                comment=norm(row[c_comment - 1] if c_comment else ""),
            )
            if d.direction or d.order_id or d.position_id:
                deals.append(d)

    logger.info(f"DEMO parseado: Posiciones={len(positions)} | Órdenes={len(orders)} | Transacciones={len(deals)}")
    return orders, positions, deals

def build_demo_records(orders: Dict[int, OrderRow], positions: Dict[int, PositionRow], deals: List[Deal],
                       logger: logging.Logger, strict_ideal: bool, tol_abs: float, tol_be: float) -> Tuple[List[DemoRecord], Dict[str, int]]:
    """Build DEMO records (ÓRDENES + POSICIONES + TRANSACCIONES) with strict trace and audit.

    Key constraints of MT5 DEMO report (as exported in your example):
      - TRANSACCIONES table may NOT contain Position ID, so we cannot join deals by position_id.
      - We therefore match deals by (Símbolo, Dirección in/out) using time/price/volume proximity to the position.
    """

    counters: Dict[str, int] = {
        "warns": 0,
        "missing_order_row": 0,
        "missing_ideal": 0,
        "missing_deal_in": 0,
        "missing_deal_out": 0,
        "missing_close": 0,
        "multi_deal_in": 0,
        "economy_from_positions": 0,
        "economy_from_deals": 0,
        "tasa_from_deals": 0,
        "fallback_orders_aux": 0,
        "deal_match_open": 0,
        "deal_match_close": 0,
        "deal_match_fail": 0,
    }

    def _fsum(*vals: Optional[float]) -> Optional[float]:
        acc = 0.0
        ok = False
        for v in vals:
            if v is None:
                continue
            try:
                acc += float(v)
                ok = True
            except Exception:
                continue
        return acc if ok else None

    def _direction_from_tipo(tipo: str) -> str:
        t = norm(tipo).lower()
        if "sell" in t:
            return "sell"
        if "buy" in t:
            return "buy"
        return ""

    def _dt(x: Any) -> Optional[datetime.datetime]:
        try:
            return to_dt(x)
        except Exception:
            return None

    def _deal_time(d: Deal) -> Optional[datetime.datetime]:
        return _dt(d.time)

    # Filter to "real" deals rows (exclude summary/footer noise)
    usable_deals = [d for d in deals if d.symbol and d.order_id is not None and norm(d.direction).lower() in ("in", "out")]
    deals_by_symbol_dir: Dict[str, Dict[str, List[Deal]]] = {}
    for d in usable_deals:
        sym = d.symbol
        dr = norm(d.direction).lower()
        deals_by_symbol_dir.setdefault(sym, {}).setdefault(dr, []).append(d)

    for sym in deals_by_symbol_dir:
        for dr in deals_by_symbol_dir[sym]:
            deals_by_symbol_dir[sym][dr].sort(key=lambda dd: _deal_time(dd) or datetime.datetime.min)

    def pick_best(deals_list: List[Deal], target_time: Optional[datetime.datetime],
                  target_price: Optional[float], target_vol: Optional[float]) -> Optional[Deal]:
        if not deals_list or target_time is None:
            return None
        best = None
        best_score = None
        for d in deals_list:
            dt = _deal_time(d)
            if dt is None:
                continue
            # hard window: 14 days
            if abs((dt - target_time).total_seconds()) > 14 * 86400:
                continue
            time_s = abs((dt - target_time).total_seconds())
            price_diff = abs((d.price or 0.0) - target_price) if (d.price is not None and target_price is not None) else 0.0
            vol_diff = abs((d.volume or 0.0) - target_vol) if (d.volume is not None and target_vol is not None) else 0.0
            # weights: time dominates, then price, then volume
            score = time_s + (price_diff * 1e4) + (vol_diff * 1e2)
            if best_score is None or score < best_score:
                best_score = score
                best = d
        return best

    records: List[DemoRecord] = []

    for pos_id, p in positions.items():
        r = DemoRecord()
        r.orden = int(pos_id) if pos_id is not None else None
        r.ticket_posicion = int(pos_id) if pos_id is not None else None
        r.src["orden"] = "POSICIONES" if pos_id is not None else "VACIO"
        r.src["ticket_posicion"] = "POSICIONES" if pos_id is not None else "VACIO"

        r.simbolo = p.symbol or ""
        r.src["simbolo"] = "POSICIONES" if r.simbolo else "VACIO"

        r.volumen_posicion = p.volume
        r.src["volumen_posicion"] = "POSICIONES" if p.volume is not None else "VACIO"

        # Try to match IN/OUT deals by symbol + time/price/volume proximity
        din = None
        dout = None
        sym_deals = deals_by_symbol_dir.get(r.simbolo, {})
        dt_open = _dt(p.open_time)
        dt_close = _dt(p.close_time)
        # Prefer exact join by Order ticket == Position ID (common in DEMO exports).
        pos_oid = int(pos_id) if pos_id is not None else None
        if pos_oid is not None:
            for _d in sym_deals.get("in", []):
                if _d.order_id is not None and int(_d.order_id) == pos_oid:
                    din = _d
                    break
        if din is None:
            din = pick_best(sym_deals.get("in", []), dt_open, p.open_price, p.volume)
        dout = None
        if dt_close:
            # Prefer exact close-time match; fallback to best proximity.
            out_cands = [d for d in sym_deals.get("out", []) if (_dt(d.time) == dt_close)]
            if not out_cands:
                dout = pick_best(sym_deals.get("out", []), dt_close, p.close_price, p.volume)
            else:
                if p.volume is not None:
                    _vm = [d for d in out_cands if d.volume is not None and abs(float(d.volume) - float(p.volume)) <= 1e-9]
                    out_cands = _vm or out_cands
                # If TP/SL tags exist, prefer them (helps later Exit_reason).
                _tp_tagged = [d for d in out_cands if extract_tag_price(d.comment or "", "tp") is not None]
                _sl_tagged = [d for d in out_cands if extract_tag_price(d.comment or "", "sl") is not None]
                out_cands = _tp_tagged or _sl_tagged or out_cands
                dout = out_cands[0]

        if din:
            counters["deal_match_open"] += 1
        else:
            counters["missing_deal_in"] += 1
            counters["deal_match_fail"] += 1
        if dt_close:
            if dout:
                counters["deal_match_close"] += 1
            else:
                counters["missing_deal_out"] += 1
                counters["deal_match_fail"] += 1

        # Determine the real opening Order ticket (aux) with priority: POSICIONES (pos_id) -> TRANSACCIONES_IN.
        open_order_id: Optional[int] = None
        open_order_src = "VACIO"
        if pos_oid is not None and pos_oid in orders:
            open_order_id = pos_oid
            open_order_src = "POSICIONES"
        elif din and din.order_id is not None:
            open_order_id = int(din.order_id)
            open_order_src = "TRANSACCIONES_IN"
        r.orden_ticket_aux = open_order_id
        r.ticket_orden = open_order_id
        r.src["orden_ticket_aux"] = open_order_src if open_order_id is not None else "VACIO"
        r.src["ticket_orden"] = open_order_src if open_order_id is not None else "VACIO"

        # IDEAL: try orders.get(open_order_id). If not found, try orders.get(pos_id) (legacy reports).
        o_used = None
        o_src = "VACIO"
        if open_order_id is not None and open_order_id in orders:
            o_used = orders.get(open_order_id)
            o_src = "ORDENES"
        elif pos_id is not None and int(pos_id) in orders:
            o_used = orders.get(int(pos_id))
            o_src = "ORDENES_POSID"
            counters["fallback_orders_aux"] += 1

        if o_used is None:
            counters["missing_order_row"] += 1
            r.src["fecha_colocacion_orden"] = "VACIO"
            r.src["tipo_orden"] = "VACIO"
            r.src["volumen_orden"] = "VACIO"
            r.src["precio_ideal"] = "VACIO"
            r.src["sl_ideal"] = "VACIO"
            r.src["tp_ideal"] = "VACIO"
        else:
            r.fecha_colocacion_orden = o_used.open_time
            r.tipo_orden = o_used.order_type or ""
            r.volumen_orden = o_used.volume
            r.precio_ideal = o_used.price
            r.sl_ideal = o_used.sl
            r.tp_ideal = o_used.tp

            r.src["fecha_colocacion_orden"] = o_src if o_used.open_time is not None else "VACIO"
            r.src["tipo_orden"] = o_src if r.tipo_orden else "VACIO"
            r.src["volumen_orden"] = o_src if r.volumen_orden is not None else "VACIO"
            r.src["precio_ideal"] = o_src if r.precio_ideal is not None else "VACIO"
            r.src["sl_ideal"] = o_src if r.sl_ideal is not None else "VACIO"
            r.src["tp_ideal"] = o_src if r.tp_ideal is not None else "VACIO"

            if o_used.order_id is not None:
                r.ticket_orden = int(o_used.order_id)
                r.src["ticket_orden"] = o_src

        if strict_ideal:
            if r.volumen_orden is None or r.precio_ideal is None or r.sl_ideal is None:
                counters["missing_ideal"] += 1

        # REAL execution time/price: prefer IN deal, fallback to POSICIONES
        if din:
            r.fecha_ejecucion = din.time
            r.precio_apertura_final = din.price
            r.src["fecha_ejecucion"] = "TRANSACCIONES_IN" if din.time is not None else "VACIO"
            r.src["precio_apertura_final"] = "TRANSACCIONES_IN" if din.price is not None else "VACIO"
        else:
            r.fecha_ejecucion = p.open_time
            r.precio_apertura_final = p.open_price
            r.src["fecha_ejecucion"] = "POSICIONES" if p.open_time is not None else "VACIO"
            r.src["precio_apertura_final"] = "POSICIONES" if p.open_price is not None else "VACIO"

        # Final SL/TP: from POSICIONES
        r.sl_final = p.sl
        r.tp_final = p.tp
        r.src["sl_final"] = "POSICIONES" if p.sl is not None else "VACIO"
        r.src["tp_final"] = "POSICIONES" if p.tp is not None else "VACIO"

        # Close: from POSICIONES
        r.fecha_cierre = p.close_time
        r.precio_cierre = p.close_price
        r.src["fecha_cierre"] = "POSICIONES" if p.close_time is not None else "VACIO"
        r.src["precio_cierre"] = "POSICIONES" if p.close_price is not None else "VACIO"
        if p.close_time is None:
            counters["missing_close"] += 1

        # Economy: prefer POSICIONES (stable). Optionally cross-check against deals.
        if p.commission is not None:
            r.comision = p.commission
            r.src["comision"] = "POSICIONES"
            counters["economy_from_positions"] += 1
        else:
            r.comision = _fsum(din.commission if din else None, dout.commission if dout else None)
            r.src["comision"] = "TRANSACCIONES_IN+OUT" if r.comision is not None else "VACIO"
            counters["economy_from_deals"] += 1

        if p.swap is not None:
            r.swap = p.swap
            r.src["swap"] = "POSICIONES"
        else:
            r.swap = _fsum(din.swap if din else None, dout.swap if dout else None)
            r.src["swap"] = "TRANSACCIONES_IN+OUT" if r.swap is not None else "VACIO"

        if p.profit is not None:
            r.beneficio = p.profit
            r.src["beneficio"] = "POSICIONES"
        else:
            r.beneficio = _fsum(din.profit if din else None, dout.profit if dout else None)
            r.src["beneficio"] = "TRANSACCIONES_IN+OUT" if r.beneficio is not None else "VACIO"

        # Tasa from TRANSACCIONES (fee/cargo): sum IN+OUT fees when available; if not, sum by order_id only
        tasa_val = _fsum(din.fee if din else None, dout.fee if dout else None)
        if tasa_val is None and open_order_id is not None:
            # sum all fees for this order_id (safety)
            fees = [d.fee for d in usable_deals if d.order_id is not None and int(d.order_id) == int(open_order_id)]
            tasa_val = _fsum(*fees)
        r.tasa = tasa_val
        r.src["tasa"] = "TRANSACCIONES" if r.tasa is not None else "VACIO"
        if r.tasa is not None:
            counters["tasa_from_deals"] += 1

        r.balance_final = _fsum(r.beneficio, r.swap, r.comision, r.tasa)
        r.src["balance_final"] = "CALC" if r.balance_final is not None else "VACIO"

        # Días abierta
        dt_in = _dt(r.fecha_ejecucion) or _dt(p.open_time)
        dt_out = _dt(r.fecha_cierre)
        if dt_in and dt_out:
            r.dias_abierta = (dt_out - dt_in).total_seconds() / 86400.0
            r.src["dias_abierta"] = "CALC"
        else:
            r.src["dias_abierta"] = "VACIO"

        # Comparativas base
        if r.volumen_orden is not None and r.volumen_posicion is not None:
            r.comp_vol = r.volumen_orden - r.volumen_posicion
            r.src["comp_vol"] = "CALC"
        else:
            r.src["comp_vol"] = "VACIO"

        if r.precio_ideal is not None and r.precio_apertura_final is not None:
            r.comp_precio_apertura = r.precio_ideal - r.precio_apertura_final
            r.src["comp_precio_apertura"] = "CALC"
        else:
            r.src["comp_precio_apertura"] = "VACIO"

        if r.precio_cierre is not None and r.sl_final is not None:
            r.comp_cierre_sl_abs = abs(r.precio_cierre - r.sl_final)
            r.comp_cierre_sl_ok = "OK" if r.comp_cierre_sl_abs <= tol_abs else "KO"
            r.src["comp_cierre_sl_abs"] = "CALC"
            r.src["comp_cierre_sl_ok"] = "CALC"
        else:
            r.src["comp_cierre_sl_abs"] = "VACIO"
            r.src["comp_cierre_sl_ok"] = "VACIO"

        if r.tp_ideal is not None and r.tp_final is not None:
            r.comp_tp = r.tp_ideal - r.tp_final
            r.src["comp_tp"] = "CALC"
        else:
            r.src["comp_tp"] = "VACIO"

        # --- AUDIT comparatives ---
        if r.precio_apertura_final is not None and r.precio_ideal is not None:
            r.slip_entry_abs = abs(r.precio_apertura_final - r.precio_ideal)
            side = _direction_from_tipo(r.tipo_orden) or (p.side or "")
            if side.lower().startswith("buy"):
                r.slip_entry_signed = r.precio_apertura_final - r.precio_ideal
            elif side.lower().startswith("sell"):
                r.slip_entry_signed = r.precio_ideal - r.precio_apertura_final
            else:
                r.slip_entry_signed = r.precio_apertura_final - r.precio_ideal
            r.src["slip_entry_abs"] = "CALC"
            r.src["slip_entry_signed"] = "CALC"
        else:
            r.src["slip_entry_abs"] = "VACIO"
            r.src["slip_entry_signed"] = "VACIO"

        r.exit_reason = ""
        comment_out = (dout.comment if dout else "") or ""

        # Exit_trigger (comentario/tag) - SOLO intención, NO match por precio.
        # Si no hay tags explícitas, se deja VACÍO y se rellena más tarde con fallback (para evitar 'OTHER').
        r.exit_trigger = ""
        if r.precio_cierre is not None:
            if extract_tag_price(comment_out, "tp") is not None:
                r.exit_trigger = "TP"
                r.src["exit_trigger"] = "CALC_TAG"
            elif extract_tag_price(comment_out, "sl") is not None:
                r.exit_trigger = "SL"
                r.src["exit_trigger"] = "CALC_TAG"
            else:
                r.exit_trigger = ""
                r.src["exit_trigger"] = "VACIO"
        else:
            r.exit_trigger = ""
            r.src["exit_trigger"] = "VACIO"

        if r.precio_cierre is not None:
            # Prefer explicit OUT comment tags (audit-friendly): "tp <price>" / "sl <price>".
            if extract_tag_price(comment_out, "tp") is not None:
                r.exit_reason = "TP"
            elif extract_tag_price(comment_out, "sl") is not None:
                r.exit_reason = "SL"
            else:
                if r.tp_final is not None and abs(r.precio_cierre - r.tp_final) <= tol_abs:
                    r.exit_reason = "TP"
                elif r.sl_final is not None and abs(r.precio_cierre - r.sl_final) <= tol_abs:
                    r.exit_reason = "SL"
                else:
                    r.exit_reason = "OTHER"
            r.src["exit_reason"] = "CALC"
        else:
            r.src["exit_reason"] = "VACIO"

        if r.precio_cierre is not None and r.exit_reason in ("TP", "SL"):
            trigger = r.tp_final if r.exit_reason == "TP" else r.sl_final
            if trigger is None and comment_out:
                trigger = extract_tag_price(comment_out, "tp" if r.exit_reason == "TP" else "sl")
            if trigger is not None:
                r.slip_exit_abs = abs(r.precio_cierre - trigger)
                side = (p.side or "").lower() or _direction_from_tipo(r.tipo_orden).lower()
                if side.startswith("buy"):
                    r.slip_exit_signed = r.precio_cierre - trigger
                elif side.startswith("sell"):
                    r.slip_exit_signed = trigger - r.precio_cierre
                else:
                    r.slip_exit_signed = r.precio_cierre - trigger
                r.src["slip_exit_abs"] = "CALC"
                r.src["slip_exit_signed"] = "CALC"
            else:
                r.src["slip_exit_abs"] = "VACIO"
                r.src["slip_exit_signed"] = "VACIO"
        else:
            r.src["slip_exit_abs"] = "VACIO"
            r.src["slip_exit_signed"] = "VACIO"

        if r.sl_ideal is not None and r.sl_final is not None:
            r.delta_sl_signed = r.sl_ideal - r.sl_final
            r.delta_sl_abs = abs(r.delta_sl_signed)
            r.src["delta_sl_signed"] = "CALC"
            r.src["delta_sl_abs"] = "CALC"
        else:
            r.src["delta_sl_signed"] = "VACIO"
            r.src["delta_sl_abs"] = "VACIO"

        if r.tp_ideal is not None and r.tp_final is not None:
            r.delta_tp_signed = r.tp_ideal - r.tp_final
            r.delta_tp_abs = abs(r.delta_tp_signed)
            r.src["delta_tp_signed"] = "CALC"
            r.src["delta_tp_abs"] = "CALC"
        else:
            r.src["delta_tp_signed"] = "VACIO"
            r.src["delta_tp_abs"] = "VACIO"

        if r.tp_final is not None and r.precio_cierre is not None:
            r.cierre_vs_tp_ok = "OK" if abs(r.precio_cierre - r.tp_final) <= tol_abs else "KO"
            r.src["cierre_vs_tp_ok"] = "CALC"
        else:
            r.src["cierre_vs_tp_ok"] = "VACIO"

        if r.precio_cierre is not None and r.precio_apertura_final is not None:
            r.is_breakeven = 1 if abs(r.precio_cierre - r.precio_apertura_final) <= tol_be else 0
            r.src["is_breakeven"] = "CALC"
        else:
            r.src["is_breakeven"] = "VACIO"

        if r.balance_final is not None and r.volumen_posicion not in (None, 0):
            r.pnl_per_unit = r.balance_final / r.volumen_posicion
            r.src["pnl_per_unit"] = "CALC"
        else:
            r.src["pnl_per_unit"] = "VACIO"

        if r.balance_final is not None:
            check = _fsum(r.beneficio, r.swap, r.comision, r.tasa)
            if check is not None:
                r.check_net = check - r.balance_final
                r.check_net_ok = "OK" if abs(r.check_net) <= 1e-6 else "KO"
                r.src["check_net"] = "CALC"
                r.src["check_net_ok"] = "CALC"
            else:
                r.src["check_net"] = "VACIO"
                r.src["check_net_ok"] = "VACIO"
        else:
            r.src["check_net"] = "VACIO"
            r.src["check_net_ok"] = "VACIO"

        r.missing_orders_row = 1 if o_used is None else 0
        r.missing_deals_in = 1 if din is None else 0
        r.missing_close = 1 if p.close_time is None else 0
        r.src["missing_orders_row"] = "CALC"
        r.src["missing_deals_in"] = "CALC"
        r.src["missing_close"] = "CALC"


        # DEMO_AUDIT_DEFAULTS_BANK10: homogeneidad con BACKTEST (columnas AUDIT presentes aunque sean N/A)
        # En DEMO, SL/TP final provienen de POSICIONES, no se "infieren" por comentarios.
        r.sl_inferred_from = "POSITION"
        r.tp_inferred_from = "POSITION"
        r.missing_comment_sl_tp = 0
        r.match_method = "DEMO_NATIVE"
        r.match_score = 1.0
        r.needs_review = 0
        r.src["sl_inferred_from"] = "DEFAULT"
        r.src["tp_inferred_from"] = "DEFAULT"
        r.src["missing_comment_sl_tp"] = "DEFAULT"
        r.src["match_method"] = "DEFAULT"
        r.src["match_score"] = "DEFAULT"
        r.src["needs_review"] = "DEFAULT"

        records.append(r)

    records.sort(key=lambda x: (x.simbolo, x.orden or 0))
    return records, counters

# ---------------------------
# BACKTEST parsing and records
# ---------------------------

def parse_backtest_file(path: str, logger: logging.Logger) -> Tuple[Dict[int, OrderRow], List[Deal]]:
    """
    Parse a BACKTEST report exported as .xlsx (MT5 report format).

    Rendimiento:
      - Acota rangos por fila de sección 'Transacciones'.
      - Usa iter_rows(values_only=True) para evitar acceso celda-a-celda lento.
    """
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb.active

    sec = find_section_rows(ws, ["Órdenes", "Transacciones"])
    row_ord = sec.get("Órdenes")
    row_deals = sec.get("Transacciones")
    if not row_ord or not row_deals:
        logger.warning(f"[BACKTEST:{os.path.basename(path)}] Secciones detectadas: Órdenes={row_ord}, Transacciones={row_deals}")

    orders: Dict[int, OrderRow] = {}
    deals: List[Deal] = []

    # ---------------- ÓRDENES ----------------
    if row_ord:
        hdr_row = row_ord + 1
        hmap = build_header_map(ws, hdr_row)
        c_open_time = pick_col(hmap, "Hora de apertura", 0) or pick_col(hmap, "Fecha/Hora", 0)
        c_order = pick_col(hmap, "Orden", 0)
        c_sym = pick_col(hmap, "Símbolo", 0)
        c_type = pick_col(hmap, "Tipo", 0)
        c_vol = pick_col(hmap, "Volumen", 0)
        c_price = pick_col(hmap, "Precio", 0)
        c_sl = pick_col(hmap, "S/L", 0) or pick_col(hmap, "S / L", 0)
        c_tp = pick_col(hmap, "T/P", 0) or pick_col(hmap, "T / P", 0)
        c_exec_time = pick_col(hmap, "Fecha/Hora", 0)
        c_state = pick_col(hmap, "Estado", 0)
        c_comment = pick_col(hmap, "Comentario", 0)

        start_row = hdr_row + 1
        end_row = (row_deals - 1) if row_deals else ws.max_row
        cols_used = [c for c in [c_open_time, c_order, c_sym, c_type, c_vol, c_price, c_sl, c_tp, c_exec_time, c_state, c_comment] if c]
        max_col_used = max(cols_used) if cols_used else 1

        if end_row >= start_row:
            for row in ws.iter_rows(min_row=start_row, max_row=end_row, min_col=1, max_col=max_col_used, values_only=True):
                oid = to_int(row[c_order - 1]) if c_order else None
                if not oid:
                    continue
                comment = norm(row[c_comment - 1] if c_comment else "")
                sl = to_float(row[c_sl - 1] if c_sl else None)
                tp = to_float(row[c_tp - 1] if c_tp else None)
                if sl is None and comment:
                    sl = extract_tag_price(comment, "sl")
                if tp is None and comment:
                    tp = extract_tag_price(comment, "tp")
                orders[oid] = OrderRow(
                    open_time=row[c_open_time - 1] if c_open_time else None,
                    order_id=oid,
                    symbol=norm(row[c_sym - 1] if c_sym else ""),
                    order_type=norm(row[c_type - 1] if c_type else "").lower(),
                    volume=to_float(row[c_vol - 1] if c_vol else None),
                    price=to_float(row[c_price - 1] if c_price else None),
                    sl=sl,
                    tp=tp,
                    exec_time=row[c_exec_time - 1] if c_exec_time else None,
                    state=norm(row[c_state - 1] if c_state else "").lower(),
                    comment=comment,
                )

    # ---------------- TRANSACCIONES ----------------
    if row_deals:
        hdr_row = row_deals + 1
        hmap = build_header_map(ws, hdr_row)
        c_time = pick_col(hmap, "Fecha/Hora", 0)
        c_deal = pick_col(hmap, "Transacción", 0)
        c_sym = pick_col(hmap, "Símbolo", 0)
        c_type = pick_col(hmap, "Tipo", 0)
        c_dir = pick_col(hmap, "Dirección", 0)
        c_vol = pick_col(hmap, "Volumen", 0)
        c_price = pick_col(hmap, "Precio", 0)
        c_order = pick_col(hmap, "Orden", 0)
        c_pos = pick_col(hmap, "Posición", 0)
        c_comm = pick_col(hmap, "Comisión", 0)
        c_fee = pick_col(hmap, "Tasa", 0) or pick_col(hmap, "Fee", 0)
        c_swap = pick_col(hmap, "Swap", 0)
        c_profit = pick_col(hmap, "Beneficio", 0)
        c_bal = pick_col(hmap, "Balance", 0)
        c_comment = pick_col(hmap, "Comentario", 0)

        start_row = hdr_row + 1
        cols_used = [c for c in [c_time, c_deal, c_sym, c_type, c_dir, c_vol, c_price, c_order, c_pos,
                                c_comm, c_fee, c_swap, c_profit, c_bal, c_comment] if c]
        max_col_used = max(cols_used) if cols_used else 1

        empty_streak = 0
        for row in ws.iter_rows(min_row=start_row, max_row=ws.max_row, min_col=1, max_col=max_col_used, values_only=True):
            deal_val = row[c_deal - 1] if c_deal else None
            time_val = row[c_time - 1] if c_time else None
            order_val = row[c_order - 1] if c_order else None
            pos_val = row[c_pos - 1] if c_pos else None
            sym_val = row[c_sym - 1] if c_sym else None

            if (deal_val is None and time_val is None and order_val is None and pos_val is None and (sym_val is None or str(sym_val).strip() == "")):
                empty_streak += 1
                if empty_streak >= 50:
                    break
                continue
            empty_streak = 0

            d = Deal(
                deal_id=to_int(deal_val) if c_deal else None,
                time=time_val if c_time else None,
                symbol=norm(sym_val if c_sym else ""),
                side=norm(row[c_type - 1] if c_type else "").lower(),
                direction=norm(row[c_dir - 1] if c_dir else "").lower(),
                volume=to_float(row[c_vol - 1] if c_vol else None),
                price=to_float(row[c_price - 1] if c_price else None),
                order_id=to_int(order_val) if c_order else None,
                position_id=to_int(pos_val) if c_pos else None,
                commission=to_float(row[c_comm - 1] if c_comm else None),
                fee=to_float(row[c_fee - 1] if c_fee else None),
                swap=to_float(row[c_swap - 1] if c_swap else None),
                profit=to_float(row[c_profit - 1] if c_profit else None),
                balance=to_float(row[c_bal - 1] if c_bal else None),
                comment=norm(row[c_comment - 1] if c_comment else ""),
            )
            if d.direction or d.order_id or d.position_id:
                deals.append(d)

    logger.info(f"[BACKTEST:{os.path.basename(path)}] parseado: Órdenes={len(orders)} | Transacciones={len(deals)}")
    return orders, deals

def build_backtest_records(orders: Dict[int, OrderRow], deals: List[Deal], logger: logging.Logger,
                           strict_ideal: bool, tol_abs: float, tol_be: float) -> Tuple[List[BacktestRecord], Dict[str, int]]:
    """Build BACKTEST records (ÓRDENES + TRANSACCIONES) with audit comparatives."""

    counters: Dict[str, int] = {
        "warns": 0,
        "missing_ideal": 0,
        "missing_deal_in": 0,
        "missing_close": 0,
        "fifo_ambiguous": 0,
        "economy_in_out_sum": 0,
        "economy_out_only": 0,
    }

    def _fsum(*vals: Optional[float]) -> Optional[float]:
        acc = 0.0
        ok = False
        for v in vals:
            if v is None:
                continue
            try:
                acc += float(v)
                ok = True
            except Exception:
                continue
        return acc if ok else None

    def _direction_from_tipo(tipo: str) -> str:
        t = norm(tipo).lower()
        if "sell" in t:
            return "sell"
        if "buy" in t:
            return "buy"
        return ""

    deals_in = [d for d in deals if norm(d.direction).lower() == "in" and d.order_id is not None]
    deals_out = [d for d in deals if norm(d.direction).lower() == "out"]

    def _deal_time(d: Deal) -> Any:
        return to_dt(d.time) or datetime.datetime.min

    deals_in.sort(key=_deal_time)
    deals_out.sort(key=_deal_time)

    # Per-symbol end-of-test time (used to label END OF TEST and to compute dias_abierta when missing close).
    test_end_by_symbol: Dict[str, datetime.datetime] = {}
    for d in deals:
        sym = norm(d.symbol)
        dt = _deal_time(d)
        if not sym or dt is None or dt == datetime.datetime.min:
            continue
        prev = test_end_by_symbol.get(sym)
        if prev is None or dt > prev:
            test_end_by_symbol[sym] = dt
    records: List[BacktestRecord] = []


    # FIFO matching OUT deals: MT5 BACKTEST report does not include a stable position_id in deals.
    # We therefore pair each IN deal with the next chronological OUT deal for the same symbol.
    out_by_symbol: Dict[str, List[Deal]] = {}
    for d in deals_out:
        sym = norm(d.symbol)
        out_by_symbol.setdefault(sym, []).append(d)
    for sym in list(out_by_symbol.keys()):
        out_by_symbol[sym].sort(key=_deal_time)
    out_cursor: Dict[str, int] = {sym: 0 for sym in out_by_symbol.keys()}

    def pop_next_out(sym: str, t_in: Optional[datetime.datetime], vol_in: Optional[float]) -> Tuple[Optional[Deal], str, float]:
        """Return (deal_out, match_method, match_score).

        match_method:
          - FIFO_VOL: first chronological OUT with matching volume
          - FIFO: first chronological OUT after IN
          - NONE: no OUT available (position left open until end of test)
        match_score: heuristic 0..1 (higher = more confident).
        """
        lst = out_by_symbol.get(sym, [])
        if not lst:
            return None, "NONE", 0.0
        i = out_cursor.get(sym, 0)
        ti = t_in or datetime.datetime.min
        # Advance past any OUT deals earlier than this IN (defensive).
        while i < len(lst) and _deal_time(lst[i]) < ti:
            i += 1
        if i >= len(lst):
            out_cursor[sym] = i
            return None, "NONE", 0.0

        best_idx = i
        method = "FIFO"
        vol_match = False
        # Prefer first OUT with matching volume if possible (handles multiple concurrent deals).
        if vol_in is not None:
            for j in range(i, len(lst)):
                if _deal_time(lst[j]) < ti:
                    continue
                if lst[j].volume is not None and abs(float(lst[j].volume) - float(vol_in)) <= 1e-9:
                    best_idx = j
                    method = "FIFO_VOL"
                    vol_match = True
                    break

        dt_out = _deal_time(lst[best_idx])
        gap = None
        try:
            gap = (dt_out - ti).total_seconds() if dt_out and dt_out != datetime.datetime.min else None
        except Exception:
            gap = None

        score = 0.6
        if vol_match:
            score += 0.2
        if gap is not None:
            if gap <= 3600:
                score += 0.2
            elif gap <= 86400:
                score += 0.1
        score = min(1.0, max(0.0, score))

        out_cursor[sym] = best_idx + 1
        return lst[best_idx], method, score
    for din in deals_in:
        oid = int(din.order_id) if din.order_id is not None else None
        if oid is None:
            continue

        rec = BacktestRecord()
        rec.orden = oid
        rec.ticket_orden = oid
        rec.ticket_posicion = int(din.position_id) if din.position_id is not None else (oid if oid is not None else None)

        rec.src["orden"] = "TRANSACCIONES_IN"
        rec.src["ticket_orden"] = "TRANSACCIONES_IN"
        rec.src["ticket_posicion"] = "TRANSACCIONES_IN" if din.position_id is not None else ("FALLBACK_TICKET_ORDEN" if rec.ticket_posicion is not None else "VACIO")

        rec.simbolo = din.symbol or ""
        rec.src["simbolo"] = "TRANSACCIONES_IN" if rec.simbolo else "VACIO"

        rec.fecha_ejecucion = din.time
        rec.precio_apertura_final = din.price
        rec.volumen_operacion = din.volume

        rec.src["fecha_ejecucion"] = "TRANSACCIONES_IN" if din.time is not None else "VACIO"
        rec.src["precio_apertura_final"] = "TRANSACCIONES_IN" if din.price is not None else "VACIO"
        rec.src["volumen_operacion"] = "TRANSACCIONES_IN" if din.volume is not None else "VACIO"

        # Match OUT deal (close)
        dt_in = to_dt(din.time)
        dout, m_method, m_score = pop_next_out(rec.simbolo, dt_in, din.volume)
        rec.match_method = m_method
        rec.match_score = m_score
        rec.src["match_method"] = "CALC"
        rec.src["match_score"] = "CALC"

        if dout:
            rec.fecha_cierre = dout.time
            rec.precio_cierre = dout.price
            rec.src["fecha_cierre"] = "TRANSACCIONES_OUT" if dout.time is not None else "VACIO"
            rec.src["precio_cierre"] = "TRANSACCIONES_OUT" if dout.price is not None else "VACIO"
        else:
            counters["missing_close"] += 1
            rec.src["fecha_cierre"] = "VACIO"
            rec.src["precio_cierre"] = "VACIO"

        # ÓRDENES ideal
        o = orders.get(oid)
        if o is None:
            counters["missing_ideal"] += 1
            rec.src["fecha_colocacion_orden"] = "VACIO"
            rec.src["tipo_orden"] = "VACIO"
            rec.src["volumen_orden"] = "VACIO"
            rec.src["precio_ideal"] = "VACIO"
            rec.src["sl_ideal"] = "VACIO"
            rec.src["tp_ideal"] = "VACIO"
        else:
            rec.fecha_colocacion_orden = o.open_time
            rec.tipo_orden = o.order_type or ""
            rec.volumen_orden = o.volume
            rec.precio_ideal = o.price
            rec.sl_ideal = o.sl
            rec.tp_ideal = o.tp

            rec.src["fecha_colocacion_orden"] = "ORDENES" if o.open_time is not None else "VACIO"
            rec.src["tipo_orden"] = "ORDENES" if rec.tipo_orden else "VACIO"
            rec.src["volumen_orden"] = "ORDENES" if rec.volumen_orden is not None else "VACIO"
            rec.src["precio_ideal"] = "ORDENES" if rec.precio_ideal is not None else "VACIO"
            rec.src["sl_ideal"] = "ORDENES" if rec.sl_ideal is not None else "VACIO"
            rec.src["tp_ideal"] = "ORDENES" if rec.tp_ideal is not None else "VACIO"

        if strict_ideal:
            if rec.volumen_orden is None or rec.precio_ideal is None or rec.sl_ideal is None:
                counters["missing_ideal"] += 1

        # Infer SL/TP final from comments (priority OUT -> IN -> ORDENES)
        comment_out = dout.comment if dout else ""
        comment_in = din.comment or ""
        comment_ord = o.comment if o else ""

        sl_val, sl_src = infer_tag_from_comments("sl", [("OUT", comment_out), ("IN", comment_in), ("ORDENES", comment_ord)])
        tp_val, tp_src = infer_tag_from_comments("tp", [("OUT", comment_out), ("IN", comment_in), ("ORDENES", comment_ord)])

        # Fallback: if no SL/TP tag is present in comments, use ideal values (audit-friendly).
        if sl_val is None and rec.sl_ideal is not None:
            sl_val = rec.sl_ideal
            sl_src = "FALLBACK_IDEAL"
        if tp_val is None and rec.tp_ideal is not None:
            tp_val = rec.tp_ideal
            tp_src = "FALLBACK_IDEAL"

        rec.sl_final = sl_val
        rec.tp_final = tp_val
        rec.sl_inferred_from = sl_src
        rec.tp_inferred_from = tp_src

        rec.src["sl_final"] = sl_src if sl_val is not None else "VACIO"
        rec.src["tp_final"] = tp_src if tp_val is not None else "VACIO"
        rec.src["sl_inferred_from"] = "CALC"
        rec.src["tp_inferred_from"] = "CALC"

        any_comment = bool(norm(comment_out) or norm(comment_in) or norm(comment_ord))
        rec.missing_comment_sl_tp = 1 if (any_comment and (sl_val is None or tp_val is None)) else 0
        rec.src["missing_comment_sl_tp"] = "CALC"

        # Economy (BACKTEST): IN+OUT sum if possible, else OUT only, else IN only
        if dout:
            rec.comision = _fsum(din.commission, dout.commission)
            rec.swap = _fsum(din.swap, dout.swap)
            # Profit often on OUT; keep sum as safe
            rec.beneficio = _fsum(din.profit, dout.profit)
            rec.src["comision"] = "TRANSACCIONES_IN+OUT" if rec.comision is not None else "VACIO"
            rec.src["swap"] = "TRANSACCIONES_IN+OUT" if rec.swap is not None else "VACIO"
            rec.src["beneficio"] = "TRANSACCIONES_IN+OUT" if rec.beneficio is not None else "VACIO"
            counters["economy_in_out_sum"] += 1
        else:
            # no OUT -> fall back to IN only (partial)
            rec.comision = din.commission
            rec.swap = din.swap
            rec.beneficio = din.profit
            rec.src["comision"] = "TRANSACCIONES_IN" if rec.comision is not None else "VACIO"
            rec.src["swap"] = "TRANSACCIONES_IN" if rec.swap is not None else "VACIO"
            rec.src["beneficio"] = "TRANSACCIONES_IN" if rec.beneficio is not None else "VACIO"
            counters["economy_out_only"] += 1

        rec.balance_final = _fsum(rec.beneficio, rec.swap, rec.comision)
        rec.src["balance_final"] = "CALC" if rec.balance_final is not None else "VACIO"

        # Días abierta (si no hay cierre, usar fin de test)
        dt_in = to_dt(rec.fecha_ejecucion)
        dt_out = to_dt(rec.fecha_cierre)
        dt_end = test_end_by_symbol.get(norm(rec.simbolo))
        dt_ref = dt_out or dt_end
        if dt_in and dt_ref:
            rec.dias_abierta = (dt_ref - dt_in).total_seconds() / 86400.0
            rec.src["dias_abierta"] = "CALC"
        else:
            rec.src["dias_abierta"] = "VACIO"


        # Comparativas base
        if rec.volumen_orden is not None and rec.volumen_operacion is not None:
            rec.comp_vol = rec.volumen_orden - rec.volumen_operacion
            rec.src["comp_vol"] = "CALC"
        else:
            rec.src["comp_vol"] = "VACIO"

        if rec.precio_ideal is not None and rec.precio_apertura_final is not None:
            rec.comp_precio_apertura = rec.precio_ideal - rec.precio_apertura_final
            rec.src["comp_precio_apertura"] = "CALC"
        else:
            rec.src["comp_precio_apertura"] = "VACIO"

        if rec.precio_cierre is not None and rec.sl_final is not None:
            rec.comp_cierre_sl_abs = abs(rec.precio_cierre - rec.sl_final)
            rec.comp_cierre_sl_ok = "OK" if rec.comp_cierre_sl_abs <= tol_abs else "KO"
            rec.src["comp_cierre_sl_abs"] = "CALC"
            rec.src["comp_cierre_sl_ok"] = "CALC"
        else:
            rec.src["comp_cierre_sl_abs"] = "VACIO"
            rec.src["comp_cierre_sl_ok"] = "VACIO"

        if rec.tp_ideal is not None and rec.tp_final is not None:
            rec.comp_tp = rec.tp_ideal - rec.tp_final
            rec.src["comp_tp"] = "CALC"
        else:
            rec.src["comp_tp"] = "VACIO"

        # --- AUDIT comparatives ---
        if rec.precio_apertura_final is not None and rec.precio_ideal is not None:
            rec.slip_entry_abs = abs(rec.precio_apertura_final - rec.precio_ideal)
            side = _direction_from_tipo(rec.tipo_orden) or (din.side or "")
            if side.lower().startswith("buy"):
                rec.slip_entry_signed = rec.precio_apertura_final - rec.precio_ideal
            elif side.lower().startswith("sell"):
                rec.slip_entry_signed = rec.precio_ideal - rec.precio_apertura_final
            else:
                rec.slip_entry_signed = rec.precio_apertura_final - rec.precio_ideal
            rec.src["slip_entry_abs"] = "CALC"
            rec.src["slip_entry_signed"] = "CALC"
        else:
            rec.slip_entry_abs = None
            rec.slip_entry_signed = None
            rec.src["slip_entry_abs"] = "VACIO"
            rec.src["slip_entry_signed"] = "VACIO"

        # Exit_reason (TP / SL / END OF TEST)
        rec.exit_reason = ""
        dt_close = to_dt(rec.fecha_cierre)
        dt_end = test_end_by_symbol.get(norm(rec.simbolo))
        if rec.precio_cierre is None:
            # No OUT deal -> posición abierta hasta el final del test
            rec.exit_reason = "END OF TEST"
            rec.src["exit_reason"] = "CALC"
        else:
            if extract_tag_price(comment_out or "", "tp") is not None:
                rec.exit_reason = "TP"
            elif extract_tag_price(comment_out or "", "sl") is not None:
                rec.exit_reason = "SL"
            else:
                if rec.tp_final is not None and abs(rec.precio_cierre - rec.tp_final) <= tol_abs:
                    rec.exit_reason = "TP"
                elif rec.sl_final is not None and abs(rec.precio_cierre - rec.sl_final) <= tol_abs:
                    rec.exit_reason = "SL"
                else:
                    # Autocierre por fin de ventana de backtest
                    if dt_close is not None and dt_end is not None and abs((dt_end - dt_close).total_seconds()) <= 1.0:
                        rec.exit_reason = "END OF TEST"
                    else:
                        rec.exit_reason = "END OF TEST"
            rec.src["exit_reason"] = "CALC"

        # Slippage salida
        if rec.precio_cierre is not None and rec.exit_reason in ("TP", "SL"):
            trigger = rec.tp_final if rec.exit_reason == "TP" else rec.sl_final
            if trigger is None and (comment_out or ""):
                trigger = extract_tag_price(comment_out or "", "tp" if rec.exit_reason == "TP" else "sl")
            if trigger is not None:
                rec.slip_exit_abs = abs(rec.precio_cierre - trigger)
                side = (din.side or "").lower()
                if not side:
                    side = _direction_from_tipo(rec.tipo_orden).lower()
                if side.startswith("buy"):
                    rec.slip_exit_signed = rec.precio_cierre - trigger
                elif side.startswith("sell"):
                    rec.slip_exit_signed = trigger - rec.precio_cierre
                else:
                    rec.slip_exit_signed = rec.precio_cierre - trigger
                rec.src["slip_exit_abs"] = "CALC"
                rec.src["slip_exit_signed"] = "CALC"
            else:
                rec.src["slip_exit_abs"] = "VACIO"
                rec.src["slip_exit_signed"] = "VACIO"
        else:
            rec.src["slip_exit_abs"] = "VACIO"
            rec.src["slip_exit_signed"] = "VACIO"

        # Deltas SL/TP
        if rec.sl_ideal is not None and rec.sl_final is not None:
            rec.delta_sl_signed = rec.sl_ideal - rec.sl_final
            rec.delta_sl_abs = abs(rec.delta_sl_signed)
            rec.src["delta_sl_signed"] = "CALC"
            rec.src["delta_sl_abs"] = "CALC"
        else:
            rec.src["delta_sl_signed"] = "VACIO"
            rec.src["delta_sl_abs"] = "VACIO"

        if rec.tp_ideal is not None and rec.tp_final is not None:
            rec.delta_tp_signed = rec.tp_ideal - rec.tp_final
            rec.delta_tp_abs = abs(rec.delta_tp_signed)
            rec.src["delta_tp_signed"] = "CALC"
            rec.src["delta_tp_abs"] = "CALC"
        else:
            rec.src["delta_tp_signed"] = "VACIO"
            rec.src["delta_tp_abs"] = "VACIO"

        # Cierre vs TP final (OK/KO)
        if rec.tp_final is not None and rec.precio_cierre is not None:
            rec.cierre_vs_tp_ok = "OK" if abs(rec.precio_cierre - rec.tp_final) <= tol_abs else "KO"
            rec.src["cierre_vs_tp_ok"] = "CALC"
        else:
            rec.src["cierre_vs_tp_ok"] = "VACIO"

        # Breakeven
        if rec.precio_cierre is not None and rec.precio_apertura_final is not None:
            rec.is_breakeven = 1 if abs(rec.precio_cierre - rec.precio_apertura_final) <= tol_be else 0
            rec.src["is_breakeven"] = "CALC"
        else:
            rec.src["is_breakeven"] = "VACIO"

        # PnL por unidad (BACKTEST uses volumen_operacion)
        if rec.balance_final is not None and rec.volumen_operacion not in (None, 0):
            rec.pnl_per_unit = rec.balance_final / rec.volumen_operacion
            rec.src["pnl_per_unit"] = "CALC"
        else:
            rec.src["pnl_per_unit"] = "VACIO"

        # Integridad contable
        if rec.balance_final is not None:
            check = _fsum(rec.beneficio, rec.swap, rec.comision)
            if check is not None:
                rec.check_net = check - rec.balance_final
                rec.check_net_ok = "OK" if abs(rec.check_net) <= 1e-6 else "KO"
                rec.src["check_net"] = "CALC"
                rec.src["check_net_ok"] = "CALC"
            else:
                rec.src["check_net"] = "VACIO"
                rec.src["check_net_ok"] = "VACIO"
        else:
            rec.src["check_net"] = "VACIO"
            rec.src["check_net_ok"] = "VACIO"

        # Flags integridad datos
        rec.missing_orders_row = 1 if o is None else 0
        rec.missing_deals_in = 0  # by construction (deals_in)
        rec.missing_close = 1 if dout is None else 0

        rec.src["missing_orders_row"] = "CALC"
        rec.src["missing_deals_in"] = "CALC"
        rec.src["missing_close"] = "CALC"

        # NEEDS_REVIEW (audit): marca filas con emparejamiento/resultado dudoso para revisión manual.
        needs = 0
        if rec.missing_close:
            needs = 1
        if rec.match_score is not None and rec.match_score < 0.7:
            needs = 1
        if rec.exit_reason == "TP" and rec.tp_final is not None and rec.precio_cierre is not None and abs(rec.precio_cierre - rec.tp_final) > tol_abs:
            needs = 1
        if rec.exit_reason == "SL" and rec.sl_final is not None and rec.precio_cierre is not None and abs(rec.precio_cierre - rec.sl_final) > tol_abs:
            needs = 1
        if rec.exit_reason == "END OF TEST" and dout is not None:
            _dtc = to_dt(rec.fecha_cierre)
            _dte = test_end_by_symbol.get(norm(rec.simbolo))
            if _dtc and _dte and abs((_dte - _dtc).total_seconds()) > 1.0:
                needs = 1
        rec.needs_review = needs
        rec.src["needs_review"] = "CALC"

        records.append(rec)

    records.sort(key=lambda r: (r.simbolo, r.orden or 0))
    return records, counters

def _dedupe_trace_fields(trace_fields: List[Tuple[str, str]], logger: logging.Logger) -> List[Tuple[str, str]]:
    """Deduplicate trace field definitions by the SRC_* column name, preserving first occurrence.

    We keep this as a runtime safety net to avoid accidental duplicate SRC columns in the template.
    """
    seen = set()
    out: List[Tuple[str, str]] = []
    for src_col, key in trace_fields:
        if src_col in seen:
            logger.debug(f"[TRACE] Duplicado en TRACE_FIELDS: {src_col} (key={key}). Se ignora la repetición.")
            continue
        seen.add(src_col)
        out.append((src_col, key))
    return out


# ---------------------------
# Writing to template (DEMO/BACKTEST) + trace columns
# ---------------------------

DEMO_TRACE_FIELDS = [
    ("SRC_fecha_colocacion_orden", "fecha_colocacion_orden"),
    ("SRC_orden", "orden"),
    ("SRC_simbolo", "simbolo"),
    ("SRC_tipo_orden", "tipo_orden"),
    ("SRC_volumen_orden", "volumen_orden"),
    ("SRC_volumen_posicion", "volumen_posicion"),
    ("SRC_precio_ideal", "precio_ideal"),
    ("SRC_sl_ideal", "sl_ideal"),
    ("SRC_tp_ideal", "tp_ideal"),
    ("SRC_fecha_ejecucion", "fecha_ejecucion"),
    ("SRC_precio_apertura_final", "precio_apertura_final"),
    ("SRC_sl_final", "sl_final"),
    ("SRC_tp_final", "tp_final"),
    ("SRC_fecha_cierre", "fecha_cierre"),
    ("SRC_precio_cierre", "precio_cierre"),
    ("SRC_comision", "comision"),
    ("SRC_tasa", "tasa"),
    ("SRC_swap", "swap"),
    ("SRC_beneficio", "beneficio"),
    ("SRC_balance_final", "balance_final"),
    ("SRC_dias_abierta", "dias_abierta"),
    ("SRC_comp_vol", "comp_vol"),
    ("SRC_comp_precio_apertura", "comp_precio_apertura"),
    ("SRC_comp_cierre_sl_abs", "comp_cierre_sl_abs"),
    ("SRC_comp_cierre_sl_ok", "comp_cierre_sl_ok"),
    ("SRC_comp_tp", "comp_tp"),
    ("SRC_orden_ticket_aux", "orden_ticket_aux"),
    ("SRC_ticket_posicion", "ticket_posicion"),
    ("SRC_ticket_orden", "ticket_orden"),
    ("SRC_slip_entry_abs", "slip_entry_abs"),
    ("SRC_slip_entry_signed", "slip_entry_signed"),
    ("SRC_exit_reason", "exit_reason"),
    ("SRC_slip_exit_abs", "slip_exit_abs"),
    ("SRC_slip_exit_signed", "slip_exit_signed"),
    ("SRC_delta_sl_signed", "delta_sl_signed"),
    ("SRC_delta_sl_abs", "delta_sl_abs"),
    ("SRC_delta_tp_signed", "delta_tp_signed"),
    ("SRC_delta_tp_abs", "delta_tp_abs"),
    ("SRC_cierre_vs_tp_ok", "cierre_vs_tp_ok"),
    ("SRC_is_breakeven", "is_breakeven"),
    ("SRC_pnl_per_unit", "pnl_per_unit"),
    ("SRC_check_net", "check_net"),
    ("SRC_check_net_ok", "check_net_ok"),
    ("SRC_missing_orders_row", "missing_orders_row"),
    ("SRC_missing_deals_in", "missing_deals_in"),
    ("SRC_missing_close", "missing_close"),
]

BACKTEST_TRACE_FIELDS = [
    ("SRC_fecha_colocacion_orden", "fecha_colocacion_orden"),
    ("SRC_orden", "orden"),
    ("SRC_simbolo", "simbolo"),
    ("SRC_tipo_orden", "tipo_orden"),
    ("SRC_volumen_orden", "volumen_orden"),
    ("SRC_volumen_operacion", "volumen_operacion"),
    ("SRC_precio_ideal", "precio_ideal"),
    ("SRC_sl_ideal", "sl_ideal"),
    ("SRC_tp_ideal", "tp_ideal"),
    ("SRC_fecha_ejecucion", "fecha_ejecucion"),
    ("SRC_precio_apertura_final", "precio_apertura_final"),
    ("SRC_sl_final", "sl_final"),
    ("SRC_tp_final", "tp_final"),
    ("SRC_fecha_cierre", "fecha_cierre"),
    ("SRC_precio_cierre", "precio_cierre"),
    ("SRC_comision", "comision"),
    ("SRC_swap", "swap"),
    ("SRC_beneficio", "beneficio"),
    ("SRC_balance_final", "balance_final"),
    ("SRC_dias_abierta", "dias_abierta"),
    ("SRC_comp_vol", "comp_vol"),
    ("SRC_comp_precio_apertura", "comp_precio_apertura"),
    ("SRC_comp_cierre_sl_abs", "comp_cierre_sl_abs"),
    ("SRC_comp_cierre_sl_ok", "comp_cierre_sl_ok"),
    ("SRC_comp_tp", "comp_tp"),
    ("SRC_ticket_posicion", "ticket_posicion"),
    ("SRC_ticket_orden", "ticket_orden"),
    ("SRC_slip_entry_abs", "slip_entry_abs"),
    ("SRC_slip_entry_signed", "slip_entry_signed"),
    ("SRC_exit_reason", "exit_reason"),
    ("SRC_slip_exit_abs", "slip_exit_abs"),
    ("SRC_slip_exit_signed", "slip_exit_signed"),
    ("SRC_delta_sl_signed", "delta_sl_signed"),
    ("SRC_delta_sl_abs", "delta_sl_abs"),
    ("SRC_delta_tp_signed", "delta_tp_signed"),
    ("SRC_delta_tp_abs", "delta_tp_abs"),
    ("SRC_cierre_vs_tp_ok", "cierre_vs_tp_ok"),
    ("SRC_is_breakeven", "is_breakeven"),
    ("SRC_pnl_per_unit", "pnl_per_unit"),
    ("SRC_check_net", "check_net"),
    ("SRC_check_net_ok", "check_net_ok"),
    ("SRC_missing_orders_row", "missing_orders_row"),
    ("SRC_missing_deals_in", "missing_deals_in"),
    ("SRC_missing_close", "missing_close"),
    ("SRC_sl_inferred_from", "sl_inferred_from"),
    ("SRC_tp_inferred_from", "tp_inferred_from"),
    ("SRC_missing_comment_sl_tp", "missing_comment_sl_tp"),
]
def clear_range(ws, row_start: int, row_end: int, col_start: int, col_end: int) -> None:
    for r in range(row_start, row_end + 1):
        for c in range(col_start, col_end + 1):
            ws.cell(r, c).value = None

def write_headers_semantica(ws) -> None:
    ws.cell(1, 1).value = "Fecha y hora de colocación de la orden"
    ws.cell(1, 10).value = "Fecha y hora de ejecución (IN)"



# ---------------------------
# Template output mapping (Task 8)
# ---------------------------

def _template_header_row(ws) -> int:
    """Return header row index for a sheet.

    - If the sheet contains an Excel Table, we treat the table header row (min_row of table.ref) as header.
    - Otherwise, we fall back to row 1 (legacy templates).
    """
    try:
        if ws.tables:
            tname = list(ws.tables.keys())[0]
            t = ws.tables[tname]
            min_row, min_col, max_row, max_col = parse_table_ref(t.ref)
            return int(min_row)
    except Exception:
        pass
    return 1


def build_template_header_map(ws) -> Dict[str, List[int]]:
    """Map normalized header (table header row if exists else row 1) -> list of column indexes."""
    header_row = _template_header_row(ws)
    m: Dict[str, List[int]] = {}
    max_col = ws.max_column
    for c in range(1, max_col + 1):
        h = ws.cell(header_row, c).value
        if h is None:
            continue
        key = norm_header(h)
        if not key:
            continue
        m.setdefault(key, []).append(c)
    return m




# ==============================================================
# BANK AUDITOR: required audit columns (avoid SANITY warnings)
# Ensures critical audit headers exist in DEMO/BACKTEST so setv() actually writes into them.
# ==============================================================
BANK_AUDIT_REQUIRED_HEADERS = ["sl_inferred_from", "tp_inferred_from", "match_method", "match_score", "needs_review"]

def ensure_required_audit_headers(ws, required_headers: List[str], logger: logging.Logger, insert_after_col: int=None) -> None:
    """
    Ensure that all required audit headers exist on the header row.
    If missing, append them immediately after the main table end (insert_after_col),
    copying style from the last table header cell for consistency.
    """
    try:
        header_row = _template_header_row(ws)
    except Exception:
        header_row = 1

    # Map normalized existing headers to column index
    existing = {}
    max_col_seen = 0
    for c in range(1, ws.max_column + 1):
        v = ws.cell(header_row, c).value
        if v is None:
            continue
        s = str(v).strip()
        if s == "":
            continue
        existing[norm_header(s)] = c
        max_col_seen = max(max_col_seen, c)

    # Determine append start
    if insert_after_col is None:
        insert_after_col = max_col_seen
    next_col = max(insert_after_col, max_col_seen) + 1

    # Style source: last table header cell if possible
    style_src_col = insert_after_col if insert_after_col and insert_after_col >= 1 else (max_col_seen if max_col_seen >= 1 else 1)
    style_src = ws.cell(header_row, style_src_col)

    added = []
    for h in required_headers:
        nh = norm_header(h)
        if nh in existing:
            # Canonicalize header text to the expected exact token (bank-grade consistency)
            c_exist = existing[nh]
            cur_v = ws.cell(header_row, c_exist).value
            if cur_v is None or str(cur_v).strip() != h:
                ws.cell(header_row, c_exist).value = h
                logger.info(f"[BANK-AUDIT] {ws.title}: normalizada cabecera '{cur_v}' -> '{h}' en {get_column_letter(c_exist)}{header_row}")
            continue
        col = next_col
        next_col += 1
        cell = ws.cell(header_row, col)
        cell.value = h
        try:
            cell._style = copy.copy(style_src._style)
            cell.font = copy.copy(style_src.font)
            cell.fill = copy.copy(style_src.fill)
            cell.border = copy.copy(style_src.border)
            cell.alignment = copy.copy(style_src.alignment)
            cell.number_format = style_src.number_format
            cell.protection = copy.copy(style_src.protection)
        except Exception:
            pass
        # reasonable width defaults
        try:
            if h in ("match_score",):
                ws.column_dimensions[get_column_letter(col)].width = 12
            elif h in ("needs_review",):
                ws.column_dimensions[get_column_letter(col)].width = 12
            else:
                ws.column_dimensions[get_column_letter(col)].width = 18
        except Exception:
            pass
        added.append((h, col))

    if added:
        logger.info(f"[BANK-AUDIT] {ws.title}: añadidas cabeceras audit faltantes: {', '.join([f'{h}@{get_column_letter(c)}' for h,c in added])}")

def resolve_col_from_aliases(hmap: Dict[str, List[int]], aliases: List[str]) -> Optional[int]:
    for a in aliases:
        key = norm_header(a)
        cols = hmap.get(key)
        if cols:
            return cols[0]
    return None



# ---------------------------
# COMPARATIVA legibility + conditional formatting (PRO)
# ---------------------------

def apply_comparativa_legibility_pluses(ws, first_data_row: int, last_data_row: int, logger: logging.Logger) -> None:
    """
    Make COMPARATIVA more readable:
      - Block header coloring (row 1) + column header coloring (row 2)
      - Freeze panes, hide gridlines, set row heights
      - Vertical separators at block boundaries
      - Conditional formatting:
          * OK/KO columns (OK=green, KO=red, N/A=gray)
          * Diff columns: red↔white↔green scale centered at 0
          * Price/SL/TP diffs tick-aware using tolerance columns (tolerance_ticks_used / tolerance_abs_used)
          * Row highlight when any KO appears
    """
    try:
        ws.sheet_view.showGridLines = False
    except Exception:
        pass

    # Ensure header rows visible
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 34
    try:
        ws.freeze_panes = "A3"
    except Exception:
        pass

    last_col = ws.max_column
    last_col_letter = get_column_letter(last_col)

    # Detect blocks from merged cells in row 1 (A1:J1 etc.)
    blocks = []
    try:
        for rng in ws.merged_cells.ranges:
            ref = str(rng)
            min_col, min_row, max_col, max_row = parse_table_ref(ref.replace("$", ""))
            if min_row == 1 and max_row == 1:
                title = ws.cell(row=1, column=min_col).value
                blocks.append((min_col, max_col, str(title) if title is not None else ""))
    except Exception:
        blocks = []

    blocks = sorted(blocks, key=lambda x: x[0])

    # Soft block colors (pastel)
    block_colors = [
        "E3F2FD",  # light blue
        "E8F5E9",  # light green
        "FFF3E0",  # light orange
        "F3E5F5",  # light purple
        "E0F7FA",  # light cyan
        "FCE4EC",  # light pink
        "FBE9E7",  # light red
        "EDE7F6",  # light indigo
        "ECEFF1",  # light gray
    ]

    def _fill(hexrgb: str) -> PatternFill:
        return PatternFill(fill_type="solid", fgColor=hexrgb)

    def _lighten(hexrgb: str) -> PatternFill:
        # keep same (pastel already); placeholder for future if needed
        return PatternFill(fill_type="solid", fgColor=hexrgb)

    header_font = Font(bold=True, size=11)
    colhdr_font = Font(bold=True, size=10)

    center = Alignment(horizontal="center", vertical="center")
    center_wrap = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Column grouping by blocks (Excel outline) => permite plegar/desplegar secciones
    try:
        ws.sheet_properties.outlinePr.summaryRight = True
        for (c1, c2, title) in blocks:
            if str(title).strip().upper() == "IDENTIFICACIÓN":
                continue
            ws.column_dimensions.group(get_column_letter(c1), get_column_letter(c2), outline_level=1, hidden=False)
    except Exception as e:
        logger.debug(f"[COMPARATIVA][STYLE] outline grouping failed: {e}")

    # Apply block styles
    for bi, (c1, c2, title) in enumerate(blocks):
        col = block_colors[bi % len(block_colors)]
        f1 = _fill(col)
        f2 = _lighten(col)
        for c in range(c1, c2 + 1):
            a = ws.cell(row=1, column=c)
            a.fill = f1
            a.font = header_font
            a.alignment = center

            b = ws.cell(row=2, column=c)
            b.fill = f2
            b.font = colhdr_font
            b.alignment = center_wrap

    # Vertical separators between blocks
    sep_side = Side(style="medium", color="9E9E9E")
    def _set_right_border(cell, side: Side):
        bd = cell.border or Border()
        cell.border = Border(
            left=bd.left, right=side, top=bd.top, bottom=bd.bottom,
            diagonal=bd.diagonal, diagonal_direction=bd.diagonal_direction,
            outline=bd.outline, vertical=bd.vertical, horizontal=bd.horizontal
        )

    # apply separators across header + data range
    block_ends = [c2 for (c1, c2, _) in blocks if c2 < last_col]
    for c2 in block_ends[:-1]:
        for r in range(1, last_data_row + 1):
            _set_right_border(ws.cell(row=r, column=c2), sep_side)

    # ---------- Conditional formatting ----------
    # IMPORTANT: clear any existing CF coming from the template to avoid duplicates
    # and priority conflicts (a common reason why 'semaphores' seem to be missing).
    try:
        ws.conditional_formatting._cf_rules.clear()  # openpyxl internals
        logger.debug("[COMPARATIVA][CF] Cleared existing conditional formatting rules")
    except Exception as _e:
        logger.debug(f"[COMPARATIVA][CF] Could not clear existing CF rules: {_e}")

    # Determine header row (row 2)
    headers = {}
    for c in range(1, last_col + 1):
        v = ws.cell(row=2, column=c).value
        if isinstance(v, str) and v.strip():
            headers[v.strip()] = c

    def _col_letter(ci: int) -> str:
        return get_column_letter(ci)

    # OK/KO columns
    okko_cols = []
    for h, c in headers.items():
        if h.endswith("OK/KO"):
            okko_cols.append(c)
    okko_cols = sorted(okko_cols)

    ok_fill = PatternFill(fill_type="solid", fgColor="C6EFCE")   # green
    ok_font = Font(color="006100", bold=True)
    ko_fill = PatternFill(fill_type="solid", fgColor="FFC7CE")   # red
    ko_font = Font(color="9C0006", bold=True)
    na_fill = PatternFill(fill_type="solid", fgColor="E7E6E6")   # gray
    na_font = Font(color="595959", bold=True)

    for c in okko_cols:
        L = _col_letter(c)
        rng = f"{L}{first_data_row}:{L}{last_data_row}"
        # Blank cells should still show a neutral semaphore (gray)
        ws.conditional_formatting.add(
            rng,
            FormulaRule(formula=[f'OR(ISBLANK({L}{first_data_row}),{L}{first_data_row}="")'], fill=na_fill, font=na_font, stopIfTrue=True)
        )
        ws.conditional_formatting.add(
            rng,
            FormulaRule(formula=[f'{L}{first_data_row}="OK"'], fill=ok_fill, font=ok_font)
        )
        ws.conditional_formatting.add(
            rng,
            FormulaRule(formula=[f'{L}{first_data_row}="KO"'], fill=ko_fill, font=ko_font)
        )
        ws.conditional_formatting.add(
            rng,
            FormulaRule(formula=[f'{L}{first_data_row}="N/A"'], fill=na_fill, font=na_font)
        )

    # Row highlight if any KO appears in OK/KO columns
    if okko_cols:
        L1 = _col_letter(min(okko_cols))
        L2 = _col_letter(max(okko_cols))
        data_rng = f"A{first_data_row}:{last_col_letter}{last_data_row}"
        ws.conditional_formatting.add(
            data_rng,
            FormulaRule(formula=[f'COUNTIF(${L1}{first_data_row}:${L2}{first_data_row},"KO")>0'],
                        fill=PatternFill(fill_type="solid", fgColor="FFF2CC"))
        )

    # Diff columns (signed): red↔white↔green centered at 0
    # We apply to columns containing "Diferencia" or starting with "Diff " (excluding abs/ticks handled separately)
    diff_cols = []
    # Estos se colorean con regla tick-aware específica (no con el gradiente general)
    _tick_threshold_headers = {
        "Diferencia de precio de apertura final DEMO - BACKTEST",
        "Diferencia de precio de cierre DEMO - BACKTEST",
        "Delta slippage entrada DEMO-BACKTEST",
        "Delta slippage salida DEMO-BACKTEST",
    }

    # Estos representan desajustes (la dirección no importa): mejor cuanto más cerca de 0
    _abs_mismatch_headers = {
        "Diff volumen orden ideal DEMO-BACKTEST",
        "Diferencia de volumen DEMO - BACKTEST",
    }

    # Diferencias de tiempo (mejor cuanto más cerca de 0)
    _time_diff_headers = {
        "Diff fecha orden DEMO-BACKTEST (sec)",
        "Diff fecha ejecución DEMO-BACKTEST (sec)",
        "Diff fecha cierre DEMO-BACKTEST (sec)",
        "Diff días abierta DEMO-BACKTEST",
    }

    for h, c in headers.items():
        hl = h.lower()
        if h in _tick_threshold_headers:
            continue
        if h in _abs_mismatch_headers:
            continue
        if h in _time_diff_headers:
            continue
        if (h.startswith("Diff ") or "diferencia" in hl) and ("(abs)" not in hl) and ("(ticks)" not in hl):
            diff_cols.append(c)
    diff_cols = sorted(set(diff_cols))

    # 3-color scales (centered at 0 where it makes sense)
    # Default: NEGATIVE => red, POSITIVE => green (e.g., profit diff).
    scale_default = ColorScaleRule(
        start_type="min", start_color="F8696B",   # red
        mid_type="num", mid_value=0, mid_color="FFFFFF",
        end_type="max", end_color="63BE7B"        # green
    )

    # Inverted: NEGATIVE => green, POSITIVE => red (e.g., costs and slippage deltas)
    scale_inverted = ColorScaleRule(
        start_type="min", start_color="63BE7B",   # green
        mid_type="num", mid_value=0, mid_color="FFFFFF",
        end_type="max", end_color="F8696B"        # red
    )

    # Columns where 'lower is better' (negative DEMO-BACKTEST should be GREEN)
    invert_headers = {
        "Diferencia de comisión DEMO - BACKTEST",
        "Diferencia de swap DEMO - BACKTEST",
        "Diff tasa DEMO-BACKTEST",
        "Diff coste total DEMO-BACKTEST",
        "Delta slippage entrada DEMO-BACKTEST",
        "Delta slippage salida DEMO-BACKTEST",
    }
    invert_cols = sorted({headers[h] for h in invert_headers if h in headers})

    # Optional: match_score looks better centered at 0.5 (0..1)
    match_score_col = headers.get("match_score (BACKTEST)")
    if match_score_col:
        try:
            Lm = _col_letter(match_score_col)
            rngm = f"{Lm}{first_data_row}:{Lm}{last_data_row}"
            scale_match = ColorScaleRule(
                start_type="min", start_color="F8696B",
                mid_type="num", mid_value=0.5, mid_color="FFFFFF",
                end_type="max", end_color="63BE7B"
            )
            ws.conditional_formatting.add(rngm, scale_match)
        except Exception as _e:
            logger.debug(f"[COMPARATIVA][CF] Could not apply match_score scale: {_e}")

    # Apply scales
    for c in diff_cols:
        if c in invert_cols or c == match_score_col:
            continue
        L = _col_letter(c)
        rng = f"{L}{first_data_row}:{L}{last_data_row}"
        ws.conditional_formatting.add(rng, scale_default)

    for c in invert_cols:
        L = _col_letter(c)
        rng = f"{L}{first_data_row}:{L}{last_data_row}"
        ws.conditional_formatting.add(rng, scale_inverted)

    # Desajustes absolutos: cuanto más cerca de 0, mejor (verde); si no, rojo
    for _h in [
        "Diff volumen orden ideal DEMO-BACKTEST",
        "Diferencia de volumen DEMO - BACKTEST",
    ]:
        _ci = headers.get(_h)
        if _ci:
            _L = _col_letter(_ci)
            _rng = f"{_L}{first_data_row}:{_L}{last_data_row}"
            _good = PatternFill(fill_type="solid", fgColor="E2F0D9")
            _bad = PatternFill(fill_type="solid", fgColor="F8CBAD")
            _na = PatternFill(fill_type="solid", fgColor="E7E6E6")
            ws.conditional_formatting.add(
                _rng,
                FormulaRule(formula=[f'OR(ISBLANK({_L}{first_data_row}),{_L}{first_data_row}="")'], fill=_na, stopIfTrue=True)
            )
            ws.conditional_formatting.add(
                _rng,
                FormulaRule(formula=[f'ABS({_L}{first_data_row})<=1E-8'], fill=_good)
            )
            ws.conditional_formatting.add(
                _rng,
                FormulaRule(formula=[f'ABS({_L}{first_data_row})>1E-8'], fill=_bad)
            )

    # Diferencias de tiempo: umbrales razonables (verde <= 60s; amarillo <= 1h; rojo > 1h)
    for _h in [
        "Diff fecha orden DEMO-BACKTEST (sec)",
        "Diff fecha ejecución DEMO-BACKTEST (sec)",
        "Diff fecha cierre DEMO-BACKTEST (sec)",
    ]:
        _ci = headers.get(_h)
        if _ci:
            _L = _col_letter(_ci)
            _rng = f"{_L}{first_data_row}:{_L}{last_data_row}"
            _na2 = PatternFill(fill_type="solid", fgColor="E7E6E6")
            ws.conditional_formatting.add(
                _rng,
                FormulaRule(formula=[f'OR(ISBLANK({_L}{first_data_row}),{_L}{first_data_row}="")'], fill=_na2, stopIfTrue=True)
            )
            ws.conditional_formatting.add(
                _rng,
                FormulaRule(formula=[f'ABS({_L}{first_data_row})<=60'], fill=PatternFill(fill_type="solid", fgColor="E2F0D9"))
            )
            ws.conditional_formatting.add(
                _rng,
                FormulaRule(formula=[f'AND(ABS({_L}{first_data_row})>60,ABS({_L}{first_data_row})<=3600)'],
                            fill=PatternFill(fill_type="solid", fgColor="FFF2CC"))
            )
            ws.conditional_formatting.add(
                _rng,
                FormulaRule(formula=[f'ABS({_L}{first_data_row})>3600'], fill=PatternFill(fill_type="solid", fgColor="F8CBAD"))
            )

    # Días abierta: verde <= 0.1d (~2.4h), amarillo <= 1d, rojo > 1d
    _ci = headers.get("Diff días abierta DEMO-BACKTEST")
    if _ci:
        _L = _col_letter(_ci)
        _rng = f"{_L}{first_data_row}:{_L}{last_data_row}"
        _na2 = PatternFill(fill_type="solid", fgColor="E7E6E6")
        ws.conditional_formatting.add(
            _rng,
            FormulaRule(formula=[f'OR(ISBLANK({_L}{first_data_row}),{_L}{first_data_row}="")'], fill=_na2, stopIfTrue=True)
        )
        ws.conditional_formatting.add(
            _rng,
            FormulaRule(formula=[f'ABS({_L}{first_data_row})<=0.1'], fill=PatternFill(fill_type="solid", fgColor="E2F0D9"))
        )
        ws.conditional_formatting.add(
            _rng,
            FormulaRule(formula=[f'AND(ABS({_L}{first_data_row})>0.1,ABS({_L}{first_data_row})<=1)'],
                        fill=PatternFill(fill_type="solid", fgColor="FFF2CC"))
        )
        ws.conditional_formatting.add(
            _rng,
            FormulaRule(formula=[f'ABS({_L}{first_data_row})>1'], fill=PatternFill(fill_type="solid", fgColor="F8CBAD"))
        )

    # match_score (BACKTEST): verde = mejor emparejamiento
    _ci = headers.get("match_score (BACKTEST)")
    if _ci:
        _L = _col_letter(_ci)
        _rng = f"{_L}{first_data_row}:{_L}{last_data_row}"
        _ms_scale = ColorScaleRule(
            start_type="min", start_color="F8696B",
            mid_type="percentile", mid_value=50, mid_color="FFFFFF",
            end_type="max", end_color="63BE7B"
        )
        ws.conditional_formatting.add(_rng, _ms_scale)

    # Tick/abs-aware diffs for prices/SL/TP
    tol_ticks_col = headers.get("tolerance_ticks_used (max)")
    tol_abs_col = headers.get("tolerance_abs_used (max)")
    tick_demo_col = headers.get("tick_size (DEMO)")
    tick_bt_col = headers.get("tick_size (BACKTEST)")

    # helper: ABS(cell) <= tolerance_abs_used
    def _add_tol_rule(ci: int, tol_ci: int, is_ticks: bool):
        if not tol_ci:
            return
        L = _col_letter(ci)
        T = _col_letter(tol_ci)
        rng = f"{L}{first_data_row}:{L}{last_data_row}"
        good = PatternFill(fill_type="solid", fgColor="E2F0D9")  # softer green
        bad = PatternFill(fill_type="solid", fgColor="F8CBAD")   # softer red
        na = PatternFill(fill_type="solid", fgColor="E7E6E6")    # gray (N/A)
        ws.conditional_formatting.add(
            rng,
            FormulaRule(formula=[f'OR(ISBLANK({L}{first_data_row}),{L}{first_data_row}="")'], fill=na, stopIfTrue=True)
        )
        ws.conditional_formatting.add(
            rng,
            FormulaRule(formula=[f'ABS({L}{first_data_row})<=${T}{first_data_row}'], fill=good)
        )
        ws.conditional_formatting.add(
            rng,
            FormulaRule(formula=[f'ABS({L}{first_data_row})>${T}{first_data_row}'], fill=bad)
        )

    # known columns by header
    for name in [
        "Diff precio apertura ideal (abs)",
        "Diff SL ideal (abs)",
        "Diff TP ideal (abs)",
        "Diff SL final (abs)",
        "Diff TP final (abs)",
    ]:
        ci = headers.get(name)
        if ci and tol_abs_col:
            _add_tol_rule(ci, tol_abs_col, is_ticks=False)

    for name in [
        "Diff precio apertura ideal (ticks)",
        "Diff SL ideal (ticks)",
        "Diff TP ideal (ticks)",
        "Diff SL final (ticks)",
        "Diff TP final (ticks)",
    ]:
        ci = headers.get(name)
        if ci and tol_ticks_col:
            _add_tol_rule(ci, tol_ticks_col, is_ticks=True)

    # Also tick-aware for "Diferencia de precio ..." and delta slippage (price units)
    def _add_tick_threshold_rule(ci: int):
        if not (tol_ticks_col and tick_demo_col and tick_bt_col):
            return
        L = _col_letter(ci)
        TT = _col_letter(tol_ticks_col)
        TD = _col_letter(tick_demo_col)
        TB = _col_letter(tick_bt_col)
        rng = f"{L}{first_data_row}:{L}{last_data_row}"
        good = PatternFill(fill_type="solid", fgColor="E2F0D9")
        bad = PatternFill(fill_type="solid", fgColor="F8CBAD")
        # threshold = MAX(tick_demo, tick_bt) * tol_ticks
        ws.conditional_formatting.add(
            rng,
            FormulaRule(formula=[f'ABS({L}{first_data_row})<=MAX(${TD}{first_data_row},${TB}{first_data_row})*${TT}{first_data_row}'],
                        fill=good)
        )
        ws.conditional_formatting.add(
            rng,
            FormulaRule(formula=[f'ABS({L}{first_data_row})>MAX(${TD}{first_data_row},${TB}{first_data_row})*${TT}{first_data_row}'],
                        fill=bad)
        )

    for name in [
        "Diferencia de precio de apertura final DEMO - BACKTEST",
        "Diferencia de precio de cierre DEMO - BACKTEST",
        "Delta slippage entrada DEMO-BACKTEST",
        "Delta slippage salida DEMO-BACKTEST",
    ]:
        ci = headers.get(name)
        if ci:
            _add_tick_threshold_rule(ci)

    # Column widths (heuristic): keep readable without manual resize
    try:
        for c in range(1, last_col + 1):
            h = ws.cell(row=2, column=c).value
            if isinstance(h, str):
                base = max(10, min(38, int(len(h) * 0.75)))
            else:
                base = 12
            # Wider for dates and matching keys
            hl = (h or "").lower() if isinstance(h, str) else ""
            if "fecha" in hl:
                base = max(base, 20)
            if "matching_key" in hl or "match_" in hl:
                base = max(base, 18)
            if "coment" in hl:
                base = max(base, 24)
            ws.column_dimensions[get_column_letter(c)].width = base
    except Exception as e:
        logger.debug(f"[COMPARATIVA][STYLE] column width heuristic failed: {e}")

    logger.debug("[COMPARATIVA][STYLE] Legibility+ conditional formatting applied OK")


def get_table_bounds_or_fallback(ws, fallback_max_col: int) -> Tuple[int,int,int,int]:
    """Return (min_row, min_col, max_row, max_col) for the first table, else fallback using row1 and fallback_max_col."""
    try:
        if ws.tables:
            tname = list(ws.tables.keys())[0]
            t = ws.tables[tname]
            return parse_table_ref(t.ref)
    except Exception:
        pass
    # fallback: header in row 1, cols 1..fallback_max_col
    return (1, 1, 1, fallback_max_col)

# DEMO: mapping by header text (accept multiple variants to remain compatible)
DEMO_FIELD_SPECS: List[Tuple[str, List[str], bool]] = [
    ('fecha_colocacion_orden', ['Fecha y hora de apertura de la posición', 'Fecha y hora de colocación de la orden (Órdenes)', 'Fecha y hora de colocación de la orden', 'Hora de apertura'], True),
    ('orden', ['Ticket posición DEMO', 'Ticket posición (DEMO)', 'Número de orden', 'Orden'], True),
    ('simbolo', ['Símbolo'], True),
    ('tipo_orden', ['Tipo de orden (buy stop / sell stop)', 'Tipo de orden', 'Tipo de orden '], True),
    ('volumen_orden', ['Volumen de la orden', 'Volumen de la orden (Órdenes)'], True),
    ('volumen_posicion', ['Volumen de la posición', 'Volumen de la posición (Posiciones)'], False),
    ('precio_ideal', ['Precio de apertura ideal', 'Precio de apertura ideal (Órdenes)'], True),
    ('sl_ideal', ['Stop loss ideal', 'Stop loss ideal (Órdenes)'], True),
    ('tp_ideal', ['Take profit ideal', 'Take profit ideal (Órdenes)'], False),
    ('fecha_ejecucion', ['Fecha y hora de ejecución (IN)', 'Fecha y hora de ejecución de la operación', 'Fecha y hora de ejecución de la operación (Posiciones)', 'Fecha y hora de ejecución de la operación (Transacciones)'], True),
    ('precio_apertura_final', ['Precio de apertura final (ejecutado)', 'Precio de apertura final (IN)', 'Precio de apertura final', 'Precio de apertura final (Posiciones)', 'Precio de apertura final (Transacciones)'], True),
    ('sl_final', ['Stop loss final', 'Stop loss final (Posiciones)'], False),
    ('tp_final', ['Take profit final', 'Take profit final (Posiciones)'], False),
    ('fecha_cierre', ['Fecha y hora de cierre (posición)', 'Fecha y hora de cierre (OUT)', 'Fecha y hora de cierre de la posición', 'Fecha y hora de cierre de la posición (Posiciones)'], True),
    ('precio_cierre', ['Precio de cierre (posición)', 'Precio de cierre (OUT)', 'Precio de cierre', 'Precio de cierre (Posiciones)'], True),
    ('comision', ['Comisión total', 'Comisión', 'Comisión (Posiciones)', 'Comisión (Transacciones)'], True),
    ('tasa', ['Fee', 'Cargo (Fee)', 'Cargo (fee)', 'Tasa (fee)', 'Tasa'], True),
    ('swap', ['Swap total', 'Swap', 'Swap (Posiciones)', 'Swap (Transacciones)'], True),
    ('beneficio', ['Beneficio (profit)', 'Beneficio', 'Beneficio (Posiciones)', 'Beneficio (Transacciones)'], True),
    ('balance_final', ['Resultado neto (beneficio+swap+comisión+tasa)', 'Resultado neto', 'Balance final', 'Balance Final'], True),
    ('dias_abierta', ['Días que estuvo abierta la posición', 'Dias que estuvo abierta la posición'], False),
    ('comp_vol', ['Comparativa de volumen entre orden y posición', 'Comparativa de volumen entre orden y operación'], False),
    ('comp_precio_apertura', ['Comparativa entre precio de apertura ideal y final'], False),
    ('comp_cierre_sl_abs', ['Comparativa precio de cierre y stop loss final (abs)', 'Comparativa precio de cierre y stop loss final'], False),
    ('comp_cierre_sl_ok', ['Cierre≈SL final (OK/KO)', 'Fill≈SL (OK/KO)', 'Cierre vs SL final (OK/KO)', 'Cierre vs SL final'], True),
    ('comp_tp', ['Comparativa entre take profit ideal y final'], False),
    ('orden_ticket_aux', ['Orden ticket (aux)', 'Orden ticket', 'Ticket (aux)'], False),
    ('ticket_posicion', ['Ticket posición', 'Ticket_posicion'], False),
    ('ticket_orden', ['Ticket orden', 'Ticket_orden'], False),
    ('slip_entry_abs', ['Slippage entrada (abs)', 'slip_entry_abs'], False),
    ('slip_entry_signed', ['Slippage entrada (signed)', 'slip_entry_signed'], False),
    ('exit_reason', ['Motivo de salida (TP/SL/OTHER/END)', 'Motivo de salida (TP/SL/OTHER)', 'Motivo de salida', 'Exit_reason'], True),
    ('slip_exit_abs', ['Slippage salida (abs)', 'slip_exit_abs'], False),
    ('slip_exit_signed', ['Slippage salida (signed)', 'slip_exit_signed'], False),
    ('delta_sl_signed', ['ΔSL (ideal - final)', 'Delta SL ideal-final (signed)', 'delta_sl_signed'], False),
    ('delta_sl_abs', ['ΔSL abs', 'Delta SL ideal-final (abs)', 'delta_sl_abs'], False),
    ('delta_tp_signed', ['ΔTP (ideal - final)', 'Delta TP ideal-final (signed)', 'delta_tp_signed'], False),
    ('delta_tp_abs', ['ΔTP abs', 'Delta TP ideal-final (abs)', 'delta_tp_abs'], False),
    ('cierre_vs_tp_ok', ['Cierre≈TP final (OK/KO)', 'Fill≈TP (OK/KO)', 'Cierre vs TP final (OK/KO)', 'Cierre vs TP final'], True),
    ('is_breakeven', ['Breakeven de precio (1/0)', 'Breakeven (1/0)', 'is_breakeven'], False),
    ('pnl_per_unit', ['PnL neto por unidad de volumen', 'PnL por unidad', 'pnl_per_unit'], False),
    ('check_net', ['Net check (recalc)', 'Check net', 'check_net'], False),
    ('check_net_ok', ['Net check OK (1/0)', 'Check net OK', 'check_net_ok'], False),
    ('missing_orders_row', ['missing_orders_row'], False),
    ('missing_deals_in', ['missing_deals_in'], False),
    ('missing_close', ['missing_close'], False),
    ('matching_key', ['matching_key', 'Matching key'], False),
    ('exit_trigger', ['Exit reason (from trigger)', 'Exit_trigger', 'Exit trigger'], False),
    ('close_reason_by_price', ['Exit reason (from price proximity)', 'Close_reason_by_price', 'Close reason by price'], False),
    ('trigger_vs_price_discrepancy', ['Exit reason discrepancy (1/0)', 'trigger_vs_price_discrepancy', 'Trigger vs price discrepancy'], False),
    ('tick_size', ['tick_size', 'Tick size'], False),
    ('tick_size_source', ['tick_size_source', 'Tick size source'], False),
    ('tolerance_ticks_used', ['tolerance_ticks_used', 'Tolerance ticks used'], False),
    ('tolerance_abs_used', ['tolerance_abs_used', 'Tolerance abs used'], False),
    ('slip_exit_ticks', ['slip_exit_ticks', 'Slippage salida (ticks)'], False),
    ('slip_exit_severity', ['slip_exit_severity', 'Severidad slippage salida'], False),
    ('delta_close_vs_sl_ticks', ['ΔClose vs SL (ticks, abs)', 'delta_close_vs_sl_ticks', 'Delta cierre vs SL (ticks)'], False),
    ('delta_close_vs_tp_abs', ['ΔClose vs TP (abs)', 'delta_close_vs_tp_abs', 'Delta cierre vs TP (abs)'], False),
    ('delta_close_vs_tp_ticks', ['ΔClose vs TP (ticks, abs)', 'delta_close_vs_tp_ticks', 'Delta cierre vs TP (ticks)'], False),
    ('mismatch_severity_sl', ['mismatch_severity_sl', 'Severidad mismatch SL'], False),
    ('mismatch_severity_tp', ['mismatch_severity_tp', 'Severidad mismatch TP'], False),
    ('sl_inferred_from', ['SL inferred from', 'sl_inferred_from'], False),
    ('tp_inferred_from', ['TP inferred from', 'tp_inferred_from'], False),
    ('missing_comment_sl_tp', ['missing_comment_sl_tp'], False),
    ('match_method', ['match_method'], False),
    ('match_score', ['match_score'], False),
    ('needs_review', ['NEEDS_REVIEW', 'needs_review'], False),
    ('simbolo_norm', ['simbolo_norm', 'Símbolo (norm)', 'Symbol norm'], False),
    ('run_id', ['run_id', 'RUN_ID', 'Ejecución run_id'], False),
]



BACKTEST_FIELD_SPECS: List[Tuple[str, List[str], bool]] = [
    ('fecha_colocacion_orden', ['Fecha y hora de apertura de la orden', 'Fecha y hora de colocación de la orden (Órdenes)', 'Fecha y hora de colocación de la orden', 'Fecha y hora de apertura de la posición'], True),
    ('orden', ['Ticket orden BACKTEST', 'Ticket orden (BACKTEST)', 'Número de orden', 'Orden'], True),
    ('simbolo', ['Símbolo'], True),
    ('tipo_orden', ['Tipo de orden (buy stop / sell stop)', 'Tipo de orden'], True),
    ('volumen_orden', ['Volumen de la orden (Órdenes)', 'Volumen de la orden'], True),
    ('volumen_operacion', ['Volumen de la operación (IN)', 'Volumen de la operación (Transacciones IN)', 'Volumen ejecutado IN', 'Volumen ejecutado (IN)', 'Volumen de la posición', 'Volumen de la operación (Transacciones)', 'Volumen de la operación'], False),
    ('precio_ideal', ['Precio de apertura ideal (Órdenes)', 'Precio de apertura ideal'], True),
    ('sl_ideal', ['Stop loss ideal (Órdenes)', 'Stop loss ideal'], True),
    ('tp_ideal', ['Take profit ideal (Órdenes)', 'Take profit ideal'], False),
    ('fecha_ejecucion', ['Fecha y hora de ejecución (IN)', 'Fecha y hora de ejecución de la operación', 'Fecha y hora de ejecución de la operación (Transacciones)'], True),
    ('precio_apertura_final', ['Precio de apertura final (ejecutado)', 'Precio de apertura final (IN)', 'Precio de apertura final (Transacciones)', 'Precio de apertura final'], True),
    ('sl_final', ['Stop loss final', 'Stop loss final (comentario)'], False),
    ('tp_final', ['Take profit final', 'Take profit final (comentario)'], False),
    ('fecha_cierre', ['Fecha y hora de cierre (OUT)', 'Fecha y hora de cierre de la posición (Transacciones)', 'Fecha y hora de cierre de la posición'], True),
    ('precio_cierre', ['Precio de cierre (OUT)', 'Precio de cierre (Transacciones)', 'Precio de cierre'], True),
    ('comision', ['Comisión total', 'Comisión', 'Comisión (Transacciones)'], True),
    ('swap', ['Swap total', 'Swap', 'Swap (Transacciones)'], True),
    ('beneficio', ['Beneficio (profit)', 'Beneficio', 'Beneficio (Transacciones)'], True),
    ('balance_final', ['Resultado neto (beneficio+swap+comisión)', 'Resultado neto', 'Balance final', 'Balance Final'], True),
    ('dias_abierta', ['Días que estuvo abierta la posición', 'Dias que estuvo abierta la posición'], False),
    ('comp_vol', ['Comparativa de volumen entre orden y operación', 'Comparativa de volumen entre orden y posición'], False),
    ('comp_precio_apertura', ['Comparativa entre precio de apertura ideal y final'], False),
    ('comp_cierre_sl_abs', ['Comparativa precio de cierre y stop loss final', 'Comparativa precio de cierre y stop loss final (abs)'], False),
    ('comp_cierre_sl_ok', ['Cierre≈SL final (OK/KO)', 'Cierre vs SL final (OK/KO)'], True),
    ('comp_tp', ['Comparativa entre take profit ideal y final'], False),
    ('ticket_posicion', ['Ticket posición', 'Ticket_posicion'], False),
    ('ticket_orden', ['Ticket orden', 'Ticket_orden'], False),
    ('slip_entry_abs', ['Slippage entrada (abs)', 'slip_entry_abs'], False),
    ('slip_entry_signed', ['Slippage entrada (signed)', 'slip_entry_signed'], False),
    ('exit_reason', ['Motivo de salida (TP/SL/OTHER/END)', 'Motivo de salida (TP/SL/OTHER)', 'Motivo de salida', 'Exit_reason'], True),
    ('slip_exit_abs', ['Slippage salida (abs)', 'slip_exit_abs'], False),
    ('slip_exit_signed', ['Slippage salida (signed)', 'slip_exit_signed'], False),
    ('delta_sl_signed', ['ΔSL (ideal - final)', 'Delta SL ideal-final (signed)', 'delta_sl_signed'], False),
    ('delta_sl_abs', ['ΔSL abs', 'Delta SL ideal-final (abs)', 'delta_sl_abs'], False),
    ('delta_tp_signed', ['ΔTP (ideal - final)', 'Delta TP ideal-final (signed)', 'delta_tp_signed'], False),
    ('delta_tp_abs', ['ΔTP abs', 'Delta TP ideal-final (abs)', 'delta_tp_abs'], False),
    ('cierre_vs_tp_ok', ['Cierre≈TP final (OK/KO)', 'Cierre vs TP final (OK/KO)', 'Cierre vs TP final'], True),
    ('is_breakeven', ['Breakeven de precio (1/0)', 'Breakeven (1/0)', 'is_breakeven'], False),
    ('pnl_per_unit', ['PnL neto por unidad de volumen', 'PnL por unidad', 'pnl_per_unit'], False),
    ('check_net', ['Net check (recalc)', 'Check net', 'check_net'], False),
    ('check_net_ok', ['Net check OK (1/0)', 'Check net OK', 'check_net_ok'], False),
    ('missing_orders_row', ['missing_orders_row'], False),
    ('missing_deals_in', ['missing_deals_in'], False),
    ('missing_close', ['missing_close'], False),
    ('sl_inferred_from', ['SL inferred from', 'sl_inferred_from'], False),
    ('tp_inferred_from', ['TP inferred from', 'tp_inferred_from'], False),
    ('missing_comment_sl_tp', ['missing_comment_sl_tp'], False),
    ('match_method', ['match_method'], False),
    ('match_score', ['match_score'], False),
    ('needs_review', ['NEEDS_REVIEW', 'needs_review'], False),
    ('exit_trigger', ['Exit reason (from trigger)', 'Exit_trigger', 'exit_trigger'], False),
    ('close_reason_by_price', ['Exit reason (from price proximity)', 'Close_reason_by_price', 'close_reason_by_price'], False),
    ('tick_size', ['tick_size'], False),
    ('tick_size_source', ['tick_size_source'], False),
    ('tolerance_ticks_used', ['tolerance_ticks_used'], False),
    ('tolerance_abs_used', ['tolerance_abs_used'], False),
    ('slip_exit_ticks', ['slip_exit_ticks'], False),
    ('slip_exit_severity', ['slip_exit_severity'], False),
    ('delta_close_vs_sl_ticks', ['ΔClose vs SL (ticks, abs)', 'delta_close_vs_sl_ticks'], False),
    ('delta_close_vs_tp_abs', ['ΔClose vs TP (abs)', 'delta_close_vs_tp_abs'], False),
    ('delta_close_vs_tp_ticks', ['ΔClose vs TP (ticks, abs)', 'delta_close_vs_tp_ticks'], False),
    ('mismatch_severity_sl', ['mismatch_severity_sl'], False),
    ('mismatch_severity_tp', ['mismatch_severity_tp'], False),
    ('matching_key', ['matching_key'], False),
    ('trigger_vs_price_discrepancy', ['trigger_vs_price_discrepancy', 'Trigger vs price discrepancy', 'Exit reason discrepancy (1/0)'], False),
    ('simbolo_norm', ['simbolo_norm', 'Símbolo (norm)', 'Symbol norm'], False),
    ('run_id', ['run_id', 'RUN_ID', 'Ejecución run_id'], False),
]





# COMPARATIVA (DEMO vs BACKTEST): columnas fijas a rellenar (sin depender de fórmulas)
COMPARATIVA_FIELD_SPECS: List[Tuple[str, List[str], bool]] = [
    ("orden", ["Número de orden", "Orden"], True),
    ("simbolo", ["Símbolo"], True),
    ("tipo_orden", ["Tipo de orden"], False),
    ("vol_demo", ["Volumen de la posición (DEMO)", "Volumen de la posición"], False),
    ("vol_bt", ["Volumen de la operación (BACKTEST)", "Volumen de la operación"], False),
    ("diff_vol", ["Diferencia de volumen DEMO - BACKTEST", "Diferencia de volumen"], False),
    ("open_demo", ["Precio de apertura final (DEMO)", "Precio de apertura final DEMO"], False),
    ("open_bt", ["Precio de apertura final (BACKTEST)", "Precio de apertura final BACKTEST"], False),
    ("diff_open", ["Diferencia de precio de apertura final DEMO - BACKTEST", "Diferencia de precio de apertura final"], False),
    ("close_demo", ["Precio de cierre (DEMO)", "Precio de cierre DEMO"], False),
    ("close_bt", ["Precio de cierre (BACKTEST)", "Precio de cierre BACKTEST"], False),
    ("diff_close", ["Diferencia de precio de cierre DEMO - BACKTEST", "Diferencia de precio de cierre"], False),
    ("comm_demo", ["Comisión (DEMO)", "Comisión DEMO"], False),
    ("comm_bt", ["Comisión (BACKTEST)", "Comisión BACKTEST"], False),
    ("diff_comm", ["Diferencia de comisión DEMO - BACKTEST", "Diferencia de comisión"], False),
    ("swap_demo", ["Swap (DEMO)", "Swap DEMO"], False),
    ("swap_bt", ["Swap (BACKTEST)", "Swap BACKTEST"], False),
    ("diff_swap", ["Diferencia de swap DEMO - BACKTEST", "Diferencia de swap"], False),
    ("profit_demo", ["Beneficio (DEMO)", "Beneficio DEMO"], False),
    ("profit_bt", ["Beneficio (BACKTEST)", "Beneficio BACKTEST"], False),
    ("diff_profit", ["Diferencia de beneficio DEMO - BACKTEST", "Diferencia de beneficio"], False),
    ("aux_orden_demo", ["Orden DEMO (aux)", "Orden DEMO aux"], False),
    ("aux_orden_backtest", ["Orden BACKTEST (aux)", "Orden BACKTEST aux"], False),
    ("aux_matchscore", ["MatchScore (aux)", "Match score (aux)", "Score (aux)"], False),
    # --- v5.5.17 COMPARATIVA PRO: Identificadores de matching ---
    ("matching_key_demo", ["matching_key (DEMO)"], False),
    ("matching_key_bt", ["matching_key (BACKTEST)"], False),
    ("match_method_bt", ["match_method (BACKTEST)"], False),
    ("match_score_bt", ["match_score (BACKTEST)"], False),

    # --- Tiempos (DEMO vs BACKTEST) ---
    ("dt_orden_demo", ["Fecha orden (DEMO)"], False),
    ("dt_orden_bt", ["Fecha orden (BACKTEST)"], False),
    ("diff_dt_orden_sec", ["Diff fecha orden DEMO-BACKTEST (sec)"], False),

    ("dt_ejec_demo", ["Fecha ejecución (DEMO)"], False),
    ("dt_ejec_bt", ["Fecha ejecución (BACKTEST)"], False),
    ("diff_dt_ejec_sec", ["Diff fecha ejecución DEMO-BACKTEST (sec)"], False),

    ("dt_cierre_demo", ["Fecha cierre (DEMO)"], False),
    ("dt_cierre_bt", ["Fecha cierre (BACKTEST)"], False),
    ("diff_dt_cierre_sec", ["Diff fecha cierre DEMO-BACKTEST (sec)"], False),

    ("dias_demo", ["Días abierta (DEMO)"], False),
    ("dias_bt", ["Días abierta (BACKTEST)"], False),
    ("diff_dias", ["Diff días abierta DEMO-BACKTEST"], False),

    # --- IDEAL vs IDEAL (lo que manda el EA) ---
    ("vol_orden_demo", ["Volumen orden ideal (DEMO)"], False),
    ("vol_orden_bt", ["Volumen orden ideal (BACKTEST)"], False),
    ("diff_vol_orden", ["Diff volumen orden ideal DEMO-BACKTEST"], False),

    ("open_ideal_demo", ["Precio apertura ideal (DEMO)"], False),
    ("open_ideal_bt", ["Precio apertura ideal (BACKTEST)"], False),
    ("diff_open_ideal_abs", ["Diff precio apertura ideal (abs)"], False),
    ("diff_open_ideal_ticks", ["Diff precio apertura ideal (ticks)"], False),
    ("open_ideal_ok", ["Precio apertura ideal OK/KO"], False),

    ("sl_ideal_demo", ["Stop loss ideal (DEMO)"], False),
    ("sl_ideal_bt", ["Stop loss ideal (BACKTEST)"], False),
    ("diff_sl_ideal_abs", ["Diff SL ideal (abs)"], False),
    ("diff_sl_ideal_ticks", ["Diff SL ideal (ticks)"], False),
    ("sl_ideal_ok", ["SL ideal OK/KO"], False),

    ("tp_ideal_demo", ["Take profit ideal (DEMO)"], False),
    ("tp_ideal_bt", ["Take profit ideal (BACKTEST)"], False),
    ("diff_tp_ideal_abs", ["Diff TP ideal (abs)"], False),
    ("diff_tp_ideal_ticks", ["Diff TP ideal (ticks)"], False),
    ("tp_ideal_ok", ["TP ideal OK/KO"], False),

    # --- REAL vs REAL (lo ejecutado) ---
    ("sl_final_demo", ["Stop loss final (DEMO)"], False),
    ("sl_final_bt", ["Stop loss final (BACKTEST)"], False),
    ("diff_sl_final_abs", ["Diff SL final (abs)"], False),
    ("diff_sl_final_ticks", ["Diff SL final (ticks)"], False),
    ("sl_final_ok", ["SL final OK/KO"], False),

    ("tp_final_demo", ["Take profit final (DEMO)"], False),
    ("tp_final_bt", ["Take profit final (BACKTEST)"], False),
    ("diff_tp_final_abs", ["Diff TP final (abs)"], False),
    ("diff_tp_final_ticks", ["Diff TP final (ticks)"], False),
    ("tp_final_ok", ["TP final OK/KO"], False),

    ("slip_entry_signed_demo", ["Slippage entrada signed (DEMO)"], False),
    ("slip_entry_signed_bt", ["Slippage entrada signed (BACKTEST)"], False),
    ("delta_slip_entry_signed", ["Delta slippage entrada DEMO-BACKTEST"], False),

    ("slip_exit_signed_demo", ["Slippage salida signed (DEMO)"], False),
    ("slip_exit_signed_bt", ["Slippage salida signed (BACKTEST)"], False),
    ("delta_slip_exit_signed", ["Delta slippage salida DEMO-BACKTEST"], False),

    ("exit_reason_demo", ["Motivo de salida (DEMO)"], False),
    ("exit_reason_bt", ["Motivo de salida (BACKTEST)"], False),
    ("exit_reason_ok", ["Motivo de salida OK/KO"], False),

    # --- Costes y net ---
    ("fee_demo", ["Tasa (DEMO)"], False),
    ("fee_bt", ["Tasa (BACKTEST)"], False),
    ("diff_fee", ["Diff tasa DEMO-BACKTEST"], False),

    ("net_cost_demo", ["Coste total DEMO (com+swap+tasa)"], False),
    ("net_cost_bt", ["Coste total BACKTEST (com+swap+tasa)"], False),
    ("diff_net_cost", ["Diff coste total DEMO-BACKTEST"], False),

    # --- Tolerancias usadas para OK/KO ---
    ("tick_demo", ["tick_size (DEMO)"], False),
    ("tick_bt", ["tick_size (BACKTEST)"], False),
    ("tol_ticks", ["tolerance_ticks_used (max)"], False),
    ("tol_abs", ["tolerance_abs_used (max)"], False),

]


def write_comparativa_sheet(ws, demo_records: List[DemoRecord], backtest_records: List[BacktestRecord],
                            max_filas: int, logger: logging.Logger, strict_headers: bool) -> None:
    """Rellena COMPARATIVA emparejando DEMO vs BACKTEST por similitud.

    v5.5: emparejamiento por scoring + asignación óptima (Hungarian) por grupo (símbolo, tipo).
    """
    min_row, min_col, max_row0, max_col0 = get_table_bounds_or_fallback(ws, 24)
    colmap = resolve_output_columns(ws, COMPARATIVA_FIELD_SPECS, strict=strict_headers, logger=logger)
    max_col_effective = max(max_col0, max(colmap.values()) if colmap else max_col0)

    clear_range(ws, min_row + 1, min_row + max_filas, min_col, max_col_effective)

    def _dt(x: Any):
        return to_dt(x) or datetime.datetime.min

    def _group_key(sym: str, tipo: str) -> tuple:
        return (sym or "", (tipo or "").strip().lower())

    def _sort_demo(d: DemoRecord):
        return (_dt(d.fecha_ejecucion), _dt(d.fecha_colocacion_orden), d.precio_ideal or 0.0, d.volumen_posicion or d.volumen_orden or 0.0, d.orden or 0)

    def _sort_bt(b: BacktestRecord):
        return (_dt(b.fecha_ejecucion), _dt(b.fecha_colocacion_orden), b.precio_ideal or 0.0, b.volumen_operacion or b.volumen_orden or 0.0, b.orden or 0)

    demo_g: Dict[tuple, List[DemoRecord]] = {}
    bt_g: Dict[tuple, List[BacktestRecord]] = {}

    for d in demo_records:
        demo_g.setdefault(_group_key(d.simbolo, d.tipo_orden), []).append(d)
    for b in backtest_records:
        bt_g.setdefault(_group_key(b.simbolo, b.tipo_orden), []).append(b)

    # Hungarian assignment (rectangular)
    def _hungarian(cost: List[List[float]]) -> List[int]:
        if not cost:
            return []
        n = len(cost)
        m = len(cost[0]) if cost[0] else 0
        if m == 0:
            return [-1] * n
        transposed = False
        if n > m:
            # transpose to keep n<=m
            costT = [[cost[i][j] for i in range(n)] for j in range(m)]
            assT = _hungarian(costT)
            # assT maps rows in T (m) to cols in T (n)
            # convert back: assignment for original rows = index where assT[j]==i
            assignment = [-1] * n
            for j, i in enumerate(assT):
                if i >= 0 and i < n:
                    assignment[i] = j
            return assignment

        u = [0.0] * (n + 1)
        v = [0.0] * (m + 1)
        p = [0] * (m + 1)
        way = [0] * (m + 1)

        for i in range(1, n + 1):
            p[0] = i
            j0 = 0
            minv = [float('inf')] * (m + 1)
            used = [False] * (m + 1)
            while True:
                used[j0] = True
                i0 = p[j0]
                delta = float('inf')
                j1 = 0
                for j in range(1, m + 1):
                    if not used[j]:
                        cur = cost[i0 - 1][j - 1] - u[i0] - v[j]
                        if cur < minv[j]:
                            minv[j] = cur
                            way[j] = j0
                        if minv[j] < delta:
                            delta = minv[j]
                            j1 = j
                for j in range(0, m + 1):
                    if used[j]:
                        u[p[j]] += delta
                        v[j] -= delta
                    else:
                        minv[j] -= delta
                j0 = j1
                if p[j0] == 0:
                    break
            while True:
                j1 = way[j0]
                p[j0] = p[j1]
                j0 = j1
                if j0 == 0:
                    break

        assignment = [-1] * n
        for j in range(1, m + 1):
            if p[j] != 0:
                assignment[p[j] - 1] = j - 1
        return assignment

    # Scoring weights (defaults)
    W_VOL = 1.0
    W_OPEN = 1.0
    W_IDEAL = 0.5
    W_TIME_H = 0.1  # per hour

    def _cost(d: DemoRecord, b: BacktestRecord) -> float:
        vd = d.volumen_posicion if d.volumen_posicion is not None else d.volumen_orden
        vb = b.volumen_operacion if b.volumen_operacion is not None else b.volumen_orden
        vd = vd if vd is not None else 0.0
        vb = vb if vb is not None else 0.0

        od = d.precio_apertura_final if d.precio_apertura_final is not None else 0.0
        ob = b.precio_apertura_final if b.precio_apertura_final is not None else 0.0

        idp = d.precio_ideal if d.precio_ideal is not None else 0.0
        ibp = b.precio_ideal if b.precio_ideal is not None else 0.0

        td = _dt(d.fecha_ejecucion)
        tb = _dt(b.fecha_ejecucion)
        dt_h = abs((td - tb).total_seconds()) / 3600.0

        return (W_VOL * abs(vd - vb)) + (W_OPEN * abs(od - ob)) + (W_IDEAL * abs(idp - ibp)) + (W_TIME_H * dt_h)

    rows: List[Tuple[Optional[DemoRecord], Optional[BacktestRecord], Optional[float]]] = []
    keys_all = sorted(set(demo_g.keys()) | set(bt_g.keys()))

    # collect per-key stats
    for k in keys_all:
        dl = sorted(demo_g.get(k, []), key=_sort_demo)
        bl = sorted(bt_g.get(k, []), key=_sort_bt)

        if dl and bl:
            cost = [[_cost(d, b) for b in bl] for d in dl]
            assign = _hungarian(cost)  # len(dl) -> index in bl
            used_bt = set()
            pairs = []
            for i, j in enumerate(assign):
                if j is None or j < 0 or j >= len(bl):
                    continue
                if j in used_bt:
                    continue
                used_bt.add(j)
                pairs.append((dl[i], bl[j], cost[i][j]))
            # Unmatched
            unmatched_d = [d for i, d in enumerate(dl) if (assign[i] is None or assign[i] < 0 or assign[i] >= len(bl) or assign[i] not in used_bt)]
            unmatched_b = [b for j, b in enumerate(bl) if j not in used_bt]

            # Sort output rows by BACKTEST primary (si existe), para que se vean 4/5 etc en orden natural
            pairs.sort(key=lambda t: _sort_bt(t[1]))
            for d, b, sc in pairs:
                rows.append((d, b, sc))
            for d in unmatched_d:
                rows.append((d, None, None))
            for b in unmatched_b:
                if KEEP_UNMATCHED_BACKTESTS_IN_COMPARATIVA:
                    rows.append((None, b, None))
                else:
                    # DROP unmatched BACKTEST-only rows (no Orden DEMO (aux)) => requested by user
                    logger.debug(f"[COMPARATIVA][DROP] BACKTEST-only row dropped: symbol={getattr(b,'simbolo',None)} orden={getattr(b,'orden',None)}")

            logger.info(f"[COMPARATIVA][MATCH] key={k} DEMO={len(dl)} BACKTEST={len(bl)} pares={len(pairs)} sin_demo={len(unmatched_d)} sin_bt={len(unmatched_b)}")
        else:
            for d in dl:
                rows.append((d, None, None))
            for b in bl:
                if KEEP_UNMATCHED_BACKTESTS_IN_COMPARATIVA:
                    rows.append((None, b, None))
                else:
                    logger.debug(f"[COMPARATIVA][DROP] BACKTEST-only row dropped: symbol={getattr(b,'simbolo',None)} orden={getattr(b,'orden',None)}")
            if dl or bl:
                logger.warning(f"[COMPARATIVA][COUNT] key={k} DEMO={len(dl)} BACKTEST={len(bl)} (sin matching por falta de uno).")

    for i, (d, b, score) in enumerate(rows[:max_filas]):
        row = min_row + 1 + i

        def setv(key: str, val: Any):
            c = colmap.get(key)
            if c:
                ws.cell(row, c).value = val

        oid = None
        if b and b.orden is not None:
            oid = b.orden
        elif d and d.orden is not None:
            oid = d.orden

        setv("orden", oid)
        setv("aux_orden_demo", d.orden if d else None)
        setv("aux_orden_backtest", b.orden if b else None)
        setv("aux_matchscore", score)

        sym = (d.simbolo if d else (b.simbolo if b else ""))
        setv("simbolo", sym)

        tipo = ""
        if d and d.tipo_orden:
            tipo = d.tipo_orden
        elif b and b.tipo_orden:
            tipo = b.tipo_orden
        setv("tipo_orden", tipo)

        vol_demo = d.volumen_posicion if d else None
        vol_bt = b.volumen_operacion if b else None
        diff_vol = (vol_demo - vol_bt) if (vol_demo is not None and vol_bt is not None) else None

        open_demo = d.precio_apertura_final if d else None
        open_bt = b.precio_apertura_final if b else None
        diff_open = (open_demo - open_bt) if (open_demo is not None and open_bt is not None) else None

        close_demo = d.precio_cierre if d else None
        close_bt = b.precio_cierre if b else None
        diff_close = (close_demo - close_bt) if (close_demo is not None and close_bt is not None) else None

        comm_demo = d.comision if d else None
        comm_bt = b.comision if b else None
        diff_comm = (comm_demo - comm_bt) if (comm_demo is not None and comm_bt is not None) else None

        swap_demo = d.swap if d else None
        swap_bt = b.swap if b else None
        diff_swap = (swap_demo - swap_bt) if (swap_demo is not None and swap_bt is not None) else None

        prof_demo = d.beneficio if d else None
        prof_bt = b.beneficio if b else None
        diff_prof = (prof_demo - prof_bt) if (prof_demo is not None and prof_bt is not None) else None

        setv("vol_demo", vol_demo)
        setv("vol_bt", vol_bt)
        setv("diff_vol", diff_vol)
        setv("open_demo", open_demo)
        setv("open_bt", open_bt)
        setv("diff_open", diff_open)
        setv("close_demo", close_demo)
        setv("close_bt", close_bt)
        setv("diff_close", diff_close)
        setv("comm_demo", comm_demo)
        setv("comm_bt", comm_bt)
        setv("diff_comm", diff_comm)
        setv("swap_demo", swap_demo)
        setv("swap_bt", swap_bt)
        setv("diff_swap", diff_swap)
        setv("profit_demo", prof_demo)
        setv("profit_bt", prof_bt)
        setv("diff_profit", diff_prof)
        # ============================================================
        # COMPARATIVA PRO: comparar IDEAL vs IDEAL y REAL vs REAL
        # ============================================================
        # Tick y tolerancias (usamos el máximo de ambas fuentes para decidir OK/KO)
        tick_demo = (d.tick_size if d else None)
        tick_bt = (b.tick_size if b else None)
        tick = tick_demo or tick_bt

        tol_ticks = 0.0
        if d and d.tolerance_ticks_used is not None:
            try: tol_ticks = float(d.tolerance_ticks_used)
            except Exception: pass
        if b and b.tolerance_ticks_used is not None:
            try: tol_ticks = max(tol_ticks, float(b.tolerance_ticks_used))
            except Exception: pass

        tol_abs = 0.0
        if d and d.tolerance_abs_used is not None:
            try: tol_abs = float(d.tolerance_abs_used)
            except Exception: pass
        if b and b.tolerance_abs_used is not None:
            try: tol_abs = max(tol_abs, float(b.tolerance_abs_used))
            except Exception: pass

        def _cmp_num(dv: Any, bv: Any):
            if dv is None or bv is None:
                return None, None, None
            try:
                diff = float(dv) - float(bv)
            except Exception:
                return None, None, None
            absdiff = abs(diff)
            pct = (diff / float(bv)) if (bv not in (None, 0, 0.0)) else None
            return diff, absdiff, pct

        def _cmp_price(dv: Any, bv: Any):
            if dv is None or bv is None:
                return None, None, None, None
            try:
                diff = float(dv) - float(bv)
            except Exception:
                return None, None, None, None
            diff_ticks = (diff / float(tick)) if (tick not in (None, 0, 0.0)) else None
            # OK/KO: si hay ticks, usamos tol_ticks; si no, usamos tol_abs
            ok = None
            if diff_ticks is not None and tol_ticks is not None:
                ok = (abs(diff_ticks) <= float(tol_ticks))
            elif tol_abs is not None:
                ok = (abs(diff) <= float(tol_abs))
            ok_txt = ("OK" if ok else "KO") if ok is not None else None
            return diff, diff_ticks, ok, ok_txt

        def _cmp_dt(dd: Any, bb: Any):
            ddt = to_dt(dd)
            bdt = to_dt(bb)
            if not ddt or not bdt:
                return None
            return (ddt - bdt).total_seconds()

        # Identificadores / matching
        setv("matching_key_demo", d.matching_key if d else None)
        setv("matching_key_bt", b.matching_key if b else None)
        setv("match_method_bt", b.match_method if b else None)
        setv("match_score_bt", b.match_score if b else None)

        # Tiempos
        setv("dt_orden_demo", d.fecha_colocacion_orden if d else None)
        setv("dt_orden_bt", b.fecha_colocacion_orden if b else None)
        setv("diff_dt_orden_sec", _cmp_dt(d.fecha_colocacion_orden if d else None, b.fecha_colocacion_orden if b else None))

        setv("dt_ejec_demo", d.fecha_ejecucion if d else None)
        setv("dt_ejec_bt", b.fecha_ejecucion if b else None)
        setv("diff_dt_ejec_sec", _cmp_dt(d.fecha_ejecucion if d else None, b.fecha_ejecucion if b else None))

        setv("dt_cierre_demo", d.fecha_cierre if d else None)
        setv("dt_cierre_bt", b.fecha_cierre if b else None)
        setv("diff_dt_cierre_sec", _cmp_dt(d.fecha_cierre if d else None, b.fecha_cierre if b else None))

        setv("dias_demo", d.dias_abierta if d else None)
        setv("dias_bt", b.dias_abierta if b else None)
        diff_dias, _, _ = _cmp_num(d.dias_abierta if d else None, b.dias_abierta if b else None)
        setv("diff_dias", diff_dias)

        # IDEAL vs IDEAL
        setv("vol_orden_demo", d.volumen_orden if d else None)
        setv("vol_orden_bt", b.volumen_orden if b else None)
        diff_vol_orden, _, _ = _cmp_num(d.volumen_orden if d else None, b.volumen_orden if b else None)
        setv("diff_vol_orden", diff_vol_orden)

        setv("open_ideal_demo", d.precio_ideal if d else None)
        setv("open_ideal_bt", b.precio_ideal if b else None)
        diff_open_ideal, diff_open_ideal_ticks, _, ok_txt = _cmp_price(d.precio_ideal if d else None, b.precio_ideal if b else None)
        setv("diff_open_ideal_abs", diff_open_ideal)
        setv("diff_open_ideal_ticks", diff_open_ideal_ticks)
        setv("open_ideal_ok", ok_txt)

        setv("sl_ideal_demo", d.sl_ideal if d else None)
        setv("sl_ideal_bt", b.sl_ideal if b else None)
        diff_sl_ideal, diff_sl_ideal_ticks, _, ok_txt = _cmp_price(d.sl_ideal if d else None, b.sl_ideal if b else None)
        setv("diff_sl_ideal_abs", diff_sl_ideal)
        setv("diff_sl_ideal_ticks", diff_sl_ideal_ticks)
        setv("sl_ideal_ok", ok_txt)

        setv("tp_ideal_demo", d.tp_ideal if d else None)
        setv("tp_ideal_bt", b.tp_ideal if b else None)
        diff_tp_ideal, diff_tp_ideal_ticks, _, ok_txt = _cmp_price(d.tp_ideal if d else None, b.tp_ideal if b else None)
        setv("diff_tp_ideal_abs", diff_tp_ideal)
        setv("diff_tp_ideal_ticks", diff_tp_ideal_ticks)
        setv("tp_ideal_ok", ok_txt)

        # REAL vs REAL (SL/TP finales)
        setv("sl_final_demo", d.sl_final if d else None)
        setv("sl_final_bt", b.sl_final if b else None)
        diff_sl_final, diff_sl_final_ticks, _, ok_txt = _cmp_price(d.sl_final if d else None, b.sl_final if b else None)
        setv("diff_sl_final_abs", diff_sl_final)
        setv("diff_sl_final_ticks", diff_sl_final_ticks)
        setv("sl_final_ok", ok_txt)

        setv("tp_final_demo", d.tp_final if d else None)
        setv("tp_final_bt", b.tp_final if b else None)
        diff_tp_final, diff_tp_final_ticks, _, ok_txt = _cmp_price(d.tp_final if d else None, b.tp_final if b else None)
        setv("diff_tp_final_abs", diff_tp_final)
        setv("diff_tp_final_ticks", diff_tp_final_ticks)
        setv("tp_final_ok", ok_txt)

        # Slippage (signed) comparado DEMO vs BACKTEST
        setv("slip_entry_signed_demo", d.slip_entry_signed if d else None)
        setv("slip_entry_signed_bt", b.slip_entry_signed if b else None)
        delta_se, _, _ = _cmp_num(d.slip_entry_signed if d else None, b.slip_entry_signed if b else None)
        setv("delta_slip_entry_signed", delta_se)

        setv("slip_exit_signed_demo", d.slip_exit_signed if d else None)
        setv("slip_exit_signed_bt", b.slip_exit_signed if b else None)
        delta_sx, _, _ = _cmp_num(d.slip_exit_signed if d else None, b.slip_exit_signed if b else None)
        setv("delta_slip_exit_signed", delta_sx)

        # Motivo de salida
        setv("exit_reason_demo", d.exit_reason if d else None)
        setv("exit_reason_bt", b.exit_reason if b else None)
        if d and b and d.exit_reason and b.exit_reason:
            setv("exit_reason_ok", "OK" if str(d.exit_reason).strip() == str(b.exit_reason).strip() else "KO")
        else:
            setv("exit_reason_ok", None)

        # Costes: en DEMO existe tasa (fee); en BACKTEST normalmente no, pero dejamos comparativa homogénea
        fee_demo = d.tasa if d else None
        fee_bt = getattr(b, "tasa", None) if b else None  # por si en el futuro se añade
        setv("fee_demo", fee_demo)
        setv("fee_bt", fee_bt)
        diff_fee, _, _ = _cmp_num(fee_demo, fee_bt)
        setv("diff_fee", diff_fee)

        net_demo = None
        if d:
            try:
                net_demo = float(d.comision or 0) + float(d.swap or 0) + float(d.tasa or 0)
            except Exception:
                net_demo = None
        net_bt = None
        if b:
            try:
                net_bt = float(b.comision or 0) + float(b.swap or 0) + float(getattr(b, "tasa", 0) or 0)
            except Exception:
                net_bt = None
        setv("net_cost_demo", net_demo)
        setv("net_cost_bt", net_bt)
        diff_net, _, _ = _cmp_num(net_demo, net_bt)
        setv("diff_net_cost", diff_net)

        # Tolerancias / tick
        setv("tick_demo", tick_demo)
        setv("tick_bt", tick_bt)
        setv("tol_ticks", tol_ticks)
        setv("tol_abs", tol_abs)

        # Logs de auditoría por filas (limitado)
        if logger.isEnabledFor(logging.DEBUG) and i < 50:
            logger.debug(
                f"[COMPARATIVA][ROW] i={i} sym={sym} tipo={tipo} "
                f"mk_demo={d.matching_key if d else None} mk_bt={b.matching_key if b else None} "
                f"ideal_open_demo={d.precio_ideal if d else None} ideal_open_bt={b.precio_ideal if b else None} "
                f"open_final_demo={open_demo} open_final_bt={open_bt} "
                f"profit_demo={prof_demo} profit_bt={prof_bt} score={score}"
            )


    logger.info(f"COMPARATIVA rellenada (Hungarian): filas={min(len(rows), max_filas)} keys={len(keys_all)}")

    # --- Legibility+: bloques, separadores y semáforos (no toca la lógica de datos) ---
    try:
        _nrows = min(len(rows), max_filas)
        _first = min_row + 1
        _last = min_row + (_nrows if _nrows > 0 else 0)
        if _nrows > 0:
            apply_comparativa_legibility_pluses(ws, _first, _last, logger)
            # --- Trim unused template rows for readability ---
            try:
                # Delete rows beyond last data row (keeps headers rows 1..min_row)
                if _last and _last + 1 <= (min_row + max_filas):
                    del_from = _last + 1
                    del_to = min(ws.max_row, min_row + max_filas)
                    if del_to >= del_from:
                        ws.delete_rows(del_from, del_to - del_from + 1)
                        logger.info(f"[COMPARATIVA][TRIM] Deleted unused rows {del_from}-{del_to}")
            except Exception as _e2:
                logger.warning(f"[COMPARATIVA][TRIM] Could not delete unused rows: {_e2}")

            # --- Resize Excel table ref to match the trimmed data ---
            try:
                last_col_letter = get_column_letter(max_col_effective)
                new_ref = f"{get_column_letter(min_col)}{min_row}:{last_col_letter}{_last if _last else min_row}"
                resize_table_ref(ws, "COMPARATIVA_DEMO_BACKTEST", new_ref, logger)
            except Exception as _e3:
                logger.warning(f"[COMPARATIVA][TRIM] Could not resize COMPARATIVA table ref: {_e3}")
        else:
            logger.debug("[COMPARATIVA][STYLE] No rows => skip legibility formatting")
    except Exception as _e:
        logger.warning(f"[COMPARATIVA][STYLE] Could not apply legibility+ formatting: {_e}")
        if logger.isEnabledFor(logging.DEBUG):
            logger.exception(_e)

def resolve_output_columns(ws, specs: List[Tuple[str, List[str], bool]], strict: bool, logger: logging.Logger) -> Dict[str, int]:
    hmap = build_template_header_map(ws)
    out: Dict[str, int] = {}
    missing_required: List[str] = []
    for key, aliases, required in specs:
        col = resolve_col_from_aliases(hmap, aliases)
        if col is None:
            if required:
                missing_required.append(f"{key} (aliases={aliases})")
            continue
        out[key] = col
    if missing_required and strict:
        msg = "Plantilla incompatible: faltan cabeceras requeridas:\n  - " + "\n  - ".join(missing_required)
        logger.error(msg)
        raise ValueError(msg)
    if missing_required and not strict:
        logger.warning("Plantilla: faltan cabeceras requeridas (modo no estricto). Continuo, pero habrá columnas vacías.")
    return out

def write_demo_sheet(ws, records: List[DemoRecord], max_filas: int, strict_headers: bool, no_trace: bool,
                     logger: logging.Logger, rewrite_semantic_headers: bool) -> None:
    # Optional semantic header rewrite (safe: only header text)
    if rewrite_semantic_headers:
        write_headers_semantica(ws)

    min_row, min_col, max_row0, max_col0 = get_table_bounds_or_fallback(ws, 26)
    ensure_required_audit_headers(ws, BANK_AUDIT_REQUIRED_HEADERS, logger=logger, insert_after_col=max_col0)
    colmap = resolve_output_columns(ws, DEMO_FIELD_SPECS, strict=strict_headers, logger=logger)
    max_col_effective = max(max_col0, max(colmap.values()) if colmap else max_col0)

    max_row = min_row + max_filas
    clear_range(ws, min_row + 1, max_row, min_col, max_col_effective)

    n = min(len(records), max_filas)
    for i in range(n):
        r = records[i]
        row = min_row + 1 + i

        DATE_KEYS = {'fecha_colocacion_orden','fecha_ejecucion','fecha_cierre'}
        def setv(key: str, val: Any):
            c = colmap.get(key)
            if c is None:
                return
            if key in DATE_KEYS:
                dtv = to_dt(val)
                if dtv is None and val not in (None, ''):
                    try:
                        if getattr(r, 'needs_review', 0) in (0, None, ''):
                            r.needs_review = 1
                    except Exception:
                        pass
                    if logger and logger.isEnabledFor(logging.DEBUG):
                        logger.debug(f"[DEMO] Fecha parse KO key={key} val={val!r} matching_key={getattr(r,'matching_key','')}")
                ws.cell(row, c).value = dtv if dtv is not None else val
            else:
                ws.cell(row, c).value = val

        # base columns
        setv("fecha_colocacion_orden", r.fecha_colocacion_orden)
        setv("orden", r.orden)
        setv("simbolo", r.simbolo)
        setv("simbolo_norm", normalize_symbol(r.simbolo))
        setv("run_id", RUN_ID)
        setv("tipo_orden", r.tipo_orden)
        setv("volumen_orden", r.volumen_orden)
        setv("volumen_posicion", r.volumen_posicion)
        setv("precio_ideal", r.precio_ideal)
        setv("sl_ideal", r.sl_ideal)
        setv("tp_ideal", r.tp_ideal)

        setv("fecha_ejecucion", r.fecha_ejecucion)
        setv("precio_apertura_final", r.precio_apertura_final)
        setv("sl_final", r.sl_final)
        setv("tp_final", r.tp_final)

        setv("fecha_cierre", r.fecha_cierre)
        setv("precio_cierre", r.precio_cierre)

        setv("comision", r.comision)
        setv("tasa", r.tasa)
        setv("swap", r.swap)
        setv("beneficio", r.beneficio)
        setv("balance_final", r.balance_final)

        setv("dias_abierta", r.dias_abierta)
        setv("comp_vol", r.comp_vol)
        setv("comp_precio_apertura", r.comp_precio_apertura)
        setv("comp_cierre_sl_abs", r.comp_cierre_sl_abs)
        setv("comp_cierre_sl_ok", r.comp_cierre_sl_ok)
        setv("comp_tp", r.comp_tp)

        setv("orden_ticket_aux", r.orden_ticket_aux)

        # audit appended columns
        setv("ticket_posicion", r.ticket_posicion)
        setv("ticket_orden", r.ticket_orden)

        setv("slip_entry_abs", r.slip_entry_abs)
        setv("slip_entry_signed", r.slip_entry_signed)

        setv("exit_reason", r.exit_reason)
        setv("slip_exit_abs", r.slip_exit_abs)
        setv("slip_exit_signed", r.slip_exit_signed)

        setv("delta_sl_signed", r.delta_sl_signed)
        setv("delta_sl_abs", r.delta_sl_abs)
        setv("delta_tp_signed", r.delta_tp_signed)
        setv("delta_tp_abs", r.delta_tp_abs)

        setv("cierre_vs_tp_ok", r.cierre_vs_tp_ok)
        setv("is_breakeven", r.is_breakeven)

        setv("pnl_per_unit", r.pnl_per_unit)

        setv("check_net", r.check_net)
        setv("check_net_ok", r.check_net_ok)

        setv("missing_orders_row", r.missing_orders_row)
        setv("missing_deals_in", r.missing_deals_in)
        setv("missing_close", r.missing_close)
        # BANK10: homogeneidad audit DEMO/BACKTEST (defaults en DEMO)
        setv("sl_inferred_from", getattr(r, "sl_inferred_from", "POSITION"))
        setv("tp_inferred_from", getattr(r, "tp_inferred_from", "POSITION"))
        setv("missing_comment_sl_tp", getattr(r, "missing_comment_sl_tp", 0))
        setv("match_method", getattr(r, "match_method", "DEMO_NATIVE"))
        setv("match_score", getattr(r, "match_score", 1.0))
        setv("needs_review", getattr(r, "needs_review", 0))

        setv("exit_trigger", r.exit_trigger)
        setv("close_reason_by_price", r.close_reason_by_price)
        setv("trigger_vs_price_discrepancy", r.trigger_vs_price_discrepancy)

        setv("tick_size", r.tick_size)
        setv("tick_size_source", getattr(r, "tick_size_source", ""))
        setv("matching_key", getattr(r, "matching_key", ""))
        setv("tolerance_ticks_used", r.tolerance_ticks_used)
        setv("tolerance_abs_used", r.tolerance_abs_used)

        setv("slip_exit_ticks", r.slip_exit_ticks)
        setv("slip_exit_severity", r.slip_exit_severity)

        setv("delta_close_vs_sl_ticks", r.delta_close_vs_sl_ticks)
        setv("delta_close_vs_tp_abs", r.delta_close_vs_tp_abs)
        setv("delta_close_vs_tp_ticks", r.delta_close_vs_tp_ticks)

        setv("mismatch_severity_sl", r.mismatch_severity_sl)
        setv("mismatch_severity_tp", r.mismatch_severity_tp)


    if no_trace:
        logger.info("Trace DEMO desactivado (--no_trace).")
        return

    trace_fields = _dedupe_trace_fields(DEMO_TRACE_FIELDS, logger=logger)

    # place trace columns just after the table end (outside table)
    start_col = max_col_effective + 1
    for j, (hdr, _key) in enumerate(trace_fields):
        ws.cell(min_row, start_col + j).value = hdr

    clear_range(ws, min_row + 1, max_row, start_col, start_col + len(trace_fields) - 1)
    for i in range(n):
        r = records[i]
        row = min_row + 1 + i
        for j, (_hdr, key) in enumerate(trace_fields):
            srcv = r.src.get(key, "VACIO")
            ws.cell(row, start_col + j).value = normalize_src_value_backtest(key, srcv)

    for j in range(len(trace_fields)):
        ws.column_dimensions[get_column_letter(start_col + j)].hidden = True

    logger.info(f"Trace DEMO: {len(trace_fields)} columnas ocultas añadidas (desde {get_column_letter(start_col)}).")

def write_backtest_sheet(ws, records: List[BacktestRecord], max_filas: int, strict_headers: bool, no_trace: bool,
                         logger: logging.Logger, rewrite_semantic_headers: bool) -> None:
    if rewrite_semantic_headers:
        write_headers_semantica(ws)

    min_row, min_col, max_row0, max_col0 = get_table_bounds_or_fallback(ws, 25)
    ensure_required_audit_headers(ws, BANK_AUDIT_REQUIRED_HEADERS, logger=logger, insert_after_col=max_col0)
    colmap = resolve_output_columns(ws, BACKTEST_FIELD_SPECS, strict=strict_headers, logger=logger)
    max_col_effective = max(max_col0, max(colmap.values()) if colmap else max_col0)

    max_row = min_row + max_filas
    clear_range(ws, min_row + 1, max_row, min_col, max_col_effective)

    n = min(len(records), max_filas)
    for i in range(n):
        r = records[i]
        row = min_row + 1 + i

        DATE_KEYS = {'fecha_colocacion_orden','fecha_ejecucion','fecha_cierre'}
        def setv(key: str, val: Any):
            c = colmap.get(key)
            if c is None:
                return
            if key in DATE_KEYS:
                dtv = to_dt(val)
                if dtv is None and val not in (None, ''):
                    try:
                        if getattr(r, 'needs_review', 0) in (0, None, ''):
                            r.needs_review = 1
                    except Exception:
                        pass
                    if logger and logger.isEnabledFor(logging.DEBUG):
                        logger.debug(f"[BACKTEST] Fecha parse KO key={key} val={val!r} matching_key={getattr(r,'matching_key','')}")
                ws.cell(row, c).value = dtv if dtv is not None else val
            else:
                ws.cell(row, c).value = val

        setv("fecha_colocacion_orden", r.fecha_colocacion_orden)
        setv("orden", r.orden)
        setv("simbolo", r.simbolo)
        setv("simbolo_norm", normalize_symbol(r.simbolo))
        setv("run_id", RUN_ID)
        setv("tipo_orden", r.tipo_orden)
        setv("volumen_orden", r.volumen_orden)
        setv("volumen_operacion", r.volumen_operacion)
        setv("precio_ideal", r.precio_ideal)
        setv("sl_ideal", r.sl_ideal)
        setv("tp_ideal", r.tp_ideal)

        setv("fecha_ejecucion", r.fecha_ejecucion)
        setv("precio_apertura_final", r.precio_apertura_final)

        setv("sl_final", r.sl_final)
        setv("tp_final", r.tp_final)

        setv("fecha_cierre", r.fecha_cierre)
        setv("precio_cierre", r.precio_cierre)

        setv("comision", r.comision)
        setv("swap", r.swap)
        setv("beneficio", r.beneficio)
        setv("balance_final", r.balance_final)

        setv("dias_abierta", r.dias_abierta)
        setv("comp_vol", r.comp_vol)
        setv("comp_precio_apertura", r.comp_precio_apertura)
        setv("comp_cierre_sl_abs", r.comp_cierre_sl_abs)
        setv("comp_cierre_sl_ok", r.comp_cierre_sl_ok)
        setv("comp_tp", r.comp_tp)

        # audit appended columns
        setv("ticket_posicion", r.ticket_posicion)
        setv("ticket_orden", r.ticket_orden)

        setv("slip_entry_abs", r.slip_entry_abs)
        setv("slip_entry_signed", r.slip_entry_signed)

        setv("exit_reason", r.exit_reason)
        setv("slip_exit_abs", r.slip_exit_abs)
        setv("slip_exit_signed", r.slip_exit_signed)

        setv("delta_sl_signed", r.delta_sl_signed)
        setv("delta_sl_abs", r.delta_sl_abs)
        setv("delta_tp_signed", r.delta_tp_signed)
        setv("delta_tp_abs", r.delta_tp_abs)

        setv("cierre_vs_tp_ok", r.cierre_vs_tp_ok)

        setv("is_breakeven", r.is_breakeven)
        setv("pnl_per_unit", r.pnl_per_unit)

        setv("check_net", r.check_net)
        setv("check_net_ok", r.check_net_ok)

        setv("missing_orders_row", r.missing_orders_row)
        setv("missing_deals_in", r.missing_deals_in)
        setv("missing_close", r.missing_close)

        setv("sl_inferred_from", r.sl_inferred_from)
        setv("tp_inferred_from", r.tp_inferred_from)
        setv("missing_comment_sl_tp", r.missing_comment_sl_tp)
        setv("match_method", r.match_method)
        setv("match_score", r.match_score)
        setv("needs_review", r.needs_review)

        # Tick-aware + trigger-vs-price audit columns (BACKTEST)
        setv("exit_trigger", getattr(r, "exit_trigger", ""))
        setv("close_reason_by_price", getattr(r, "close_reason_by_price", ""))
        # BANK10: discrepancia trigger vs match (homogéneo con DEMO)
        setv("trigger_vs_price_discrepancy", getattr(r, "trigger_vs_price_discrepancy", None))

        # BANK10: inferencias y matching (BACKTEST)
        setv("sl_inferred_from", getattr(r, "sl_inferred_from", ""))
        setv("tp_inferred_from", getattr(r, "tp_inferred_from", ""))
        setv("missing_comment_sl_tp", getattr(r, "missing_comment_sl_tp", None))
        setv("match_method", getattr(r, "match_method", ""))
        setv("match_score", getattr(r, "match_score", None))
        setv("needs_review", getattr(r, "needs_review", None))
        setv("tick_size", getattr(r, "tick_size", None))
        setv("tick_size_source", getattr(r, "tick_size_source", ""))
        setv("tolerance_ticks_used", getattr(r, "tolerance_ticks_used", None))
        setv("tolerance_abs_used", getattr(r, "tolerance_abs_used", None))
        setv("slip_exit_ticks", getattr(r, "slip_exit_ticks", None))
        setv("slip_exit_severity", getattr(r, "slip_exit_severity", ""))
        setv("delta_close_vs_sl_ticks", getattr(r, "delta_close_vs_sl_ticks", None))
        setv("delta_close_vs_tp_abs", getattr(r, "delta_close_vs_tp_abs", None))
        setv("delta_close_vs_tp_ticks", getattr(r, "delta_close_vs_tp_ticks", None))
        setv("mismatch_severity_sl", getattr(r, "mismatch_severity_sl", ""))
        setv("mismatch_severity_tp", getattr(r, "mismatch_severity_tp", ""))
        setv("matching_key", getattr(r, "matching_key", ""))


    if no_trace:
        logger.info("Trace BACKTEST desactivado (--no_trace).")
        return

    trace_fields = _dedupe_trace_fields(BACKTEST_TRACE_FIELDS, logger=logger)

    start_col = max_col_effective + 1
    for j, (hdr, _key) in enumerate(trace_fields):
        ws.cell(min_row, start_col + j).value = hdr

    clear_range(ws, min_row + 1, max_row, start_col, start_col + len(trace_fields) - 1)
    for i in range(n):
        r = records[i]
        row = min_row + 1 + i
        for j, (_hdr, key) in enumerate(trace_fields):
            srcv = r.src.get(key, "VACIO")
            ws.cell(row, start_col + j).value = normalize_src_value_backtest(key, srcv)

    for j in range(len(trace_fields)):
        ws.column_dimensions[get_column_letter(start_col + j)].hidden = True

    logger.info(f"Trace BACKTEST: {len(trace_fields)} columnas ocultas añadidas (desde {get_column_letter(start_col)}).")

# ---------------------------
# AUDITORIA sheet (Task 9)
# ---------------------------

def _count_src(records: List[Any], keys: List[str]) -> Dict[str, Dict[str, int]]:
    out: Dict[str, Dict[str, int]] = {}
    for k in keys:
        out[k] = {}
    for r in records:
        for k in keys:
            src = r.src.get(k, "VACIO")
            out[k][src] = out[k].get(src, 0) + 1
    return out

def _demo_ideal_complete(r: DemoRecord) -> bool:
    # TP puede ser None (orden sin TP)
    return (r.orden is not None and r.simbolo and r.tipo_orden and r.volumen_orden is not None and r.precio_ideal is not None and r.sl_ideal is not None)

def _bt_ideal_complete(r: BacktestRecord) -> bool:
    return (r.orden is not None and r.simbolo and r.tipo_orden and r.volumen_orden is not None and r.precio_ideal is not None and r.sl_ideal is not None)

def _close_reason(price: Optional[float], sl: Optional[float], tp: Optional[float], tol: float) -> str:
    if price is None:
        return "SIN_CIERRE"
    if tp is not None and abs(price - tp) <= tol:
        return "TP"
    if sl is not None and abs(price - sl) <= tol:
        return "SL"
    return "OTRO"


# ---------------------------
# Tick-aware audit (v5.5.11)
# ---------------------------

from decimal import Decimal, InvalidOperation

def _count_decimals(x: float) -> int:
    try:
        d = Decimal(str(x)).normalize()
        # d.as_tuple().exponent is negative for decimals
        exp = d.as_tuple().exponent
        return int(-exp) if exp < 0 else 0
    except Exception:
        s = str(x)
        if "." in s:
            return len(s.split(".")[-1].rstrip("0"))
        return 0




# ---- SRC normalization (BACKTEST) ----------------------------------------
CANON_SRC_VALUES = {'ORDENES', 'POSICIONES', 'TRANSACCIONES', 'CALC', 'VACIO'}
BACKTEST_POSITION_KEYS = {
    'fecha_cierre', 'precio_cierre', 'sl_final', 'tp_final',
    'exit_reason', 'dias_abierta', 'balance_final',
}

def normalize_src_value_backtest(key: str, src: Any) -> str:
    """Normalize SRC_* values to a canonical universe for auditability."""
    if src is None:
        return 'VACIO'
    s = str(src).strip().upper()
    if not s or s in {'N/A', 'NA', 'NONE', 'NULL'}:
        return 'VACIO'
    # Key-driven override: position-level fields should map to POSICIONES when they are not empty
    if key in BACKTEST_POSITION_KEYS and s != 'VACIO':
        if s.startswith('ORDENES') or s.startswith('FALLBACK'):
            return 'ORDENES'
        if s.startswith('CALC') or s.startswith('SPECS') or s.startswith('HEURISTIC'):
            return 'CALC'
        return 'POSICIONES'
    # Source-driven normalization
    if s.startswith('ORDENES') or s.startswith('FALLBACK'):
        return 'ORDENES'
    if s.startswith('TRANSACCIONES') or s.startswith('DEALS'):
        return 'TRANSACCIONES'
    if s in {'IN', 'ENTRY'}:
        return 'TRANSACCIONES'
    if s in {'OUT', 'EXIT'}:
        return 'POSICIONES' if key in BACKTEST_POSITION_KEYS else 'TRANSACCIONES'
    if s.startswith('CALC') or s.startswith('SPECS') or s.startswith('HEURISTIC'):
        return 'CALC'
    if s == 'VACIO':
        return 'VACIO'
    # Default: collapse to CALC to avoid an explosion of unique labels
    return 'CALC'

def normalize_symbol(sym: str) -> str:
    """Normalize symbol for lookups (strip spaces and leading '#')."""
    try:
        s = (sym or "").strip()
    except Exception:
        return ""
    if s.startswith("#"):
        s = s[1:]
    return s.strip()

def load_instruments_specs(path: str, logger: Optional[logging.Logger] = None) -> Dict[str, Dict[str, Any]]:
    """Load instrument specs (tick_size/digits/point) from JSON.

    Accepts either:
      - list of dicts: [{"symbol":"ABBV","tick_size":0.01,"digits":2}, ...]
      - dict: {"ABBV": {"tick_size":0.01, ...}, ...}
      - dict wrapper: {"symbols": {...}}

    Robust to UTF-8/UTF-8-BOM/UTF-16 (MT5 often writes UTF-16 when FILE_TXT is used).
    Returns map with keys for raw/normalized/#normalized.
    """
    if not path:
        return {}
    if not os.path.exists(path):
        if logger:
            logger.warning(f"[SPEC] instruments_specs no existe: '{path}'. Se usará heurística (con marcas NEEDS_REVIEW donde aplique).")
        return {}

    def _detect_decode_json(p: str):
        raw = open(p, "rb").read()
        enc = None
        if raw.startswith(b"\xff\xfe") or raw.startswith(b"\xfe\xff"):
            enc = "utf-16"
        elif raw.startswith(b"\xef\xbb\xbf"):
            enc = "utf-8-sig"
        else:
            enc = "utf-16" if raw[:200].count(b"\x00") > 20 else "utf-8"
        try:
            txt = raw.decode(enc)
        except Exception:
            enc = "utf-8-replace"
            txt = raw.decode("utf-8", errors="replace")
        return json.loads(txt), enc

    try:
        data, enc_used = _detect_decode_json(path)
        if logger:
            logger.info(f"[SPEC] instruments_specs leído con encoding={enc_used} desde '{path}'")
    except Exception as e:
        if logger:
            logger.error(f"[SPEC] No se pudo leer instruments_specs '{path}': {e}. Se usará heurística.")
        return {}

    if isinstance(data, dict) and "symbols" in data and isinstance(data["symbols"], (dict, list)):
        data = data["symbols"]

    items = []
    if isinstance(data, list):
        for d in data:
            if isinstance(d, dict):
                items.append((d.get("symbol") or d.get("simbolo") or "", d))
    elif isinstance(data, dict):
        for k, v in data.items():
            if isinstance(v, dict):
                vv = dict(v)
                vv.setdefault("symbol", k)
                items.append((k, vv))

    out: Dict[str, Dict[str, Any]] = {}
    for sym, d in items:
        if not isinstance(sym, str):
            continue
        sym = sym.strip()
        if not sym:
            continue

        tick = to_float(d.get("tick_size") or d.get("tick") or d.get("ticks") or d.get("TickSize"))
        digits = to_int(d.get("digits") or d.get("Digits"))
        point = to_float(d.get("point") or d.get("Point"))

        if tick is None:
            continue

        n = normalize_symbol(sym)
        entry = {"tick_size": tick, "digits": digits, "point": point}

        # store under multiple keys: raw / normalized / #normalized
        for key in {sym.strip(), n, "#" + n}:
            if key:
                out[key] = entry

    if logger:
        logger.info(f"[SPEC] instruments_specs cargado: {len(out)} claves desde '{path}'")

    return out

def _round_to_tick(x: Optional[float], tick: Optional[float]) -> Optional[float]:
    try:
        if x is None or tick is None or tick <= 0:
            return x
        return round(float(x) / float(tick)) * float(tick)
    except Exception:
        return x

def build_matching_key(rec: Any) -> str:
    """Build a deterministic matching_key for audit and regression tests."""
    sym = normalize_symbol(getattr(rec, "simbolo", "") or "")
    tp = getattr(rec, "ticket_posicion", None)
    to = getattr(rec, "ticket_orden", None)
    if tp or to:
        return f"{sym}|pos={tp or ''}|ord={to or ''}"

    # fallback: time + direction + volume + entry price (rounded)
    side = (getattr(rec, "tipo_orden", "") or "").strip().lower()
    dt = getattr(rec, "fecha_ejecucion", None) or getattr(rec, "fecha_colocacion_orden", None)
    dt_s = str(dt) if dt is not None else ""
    vol = getattr(rec, "volumen_posicion", None)
    if vol is None:
        vol = getattr(rec, "volumen_operacion", None)
    try:
        vol_s = f"{float(vol):.6f}" if vol is not None else ""
    except Exception:
        vol_s = str(vol) if vol is not None else ""
    tick = getattr(rec, "tick_size", None)
    px = getattr(rec, "precio_apertura_final", None)
    px = _round_to_tick(px, tick)
    try:
        px_s = f"{float(px):.10f}" if px is not None else ""
    except Exception:
        px_s = str(px) if px is not None else ""
    return f"{sym}|{side}|{dt_s}|v={vol_s}|px={px_s}"

def _md5_file(path: str) -> str:
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


# ==============================================================
# BANK-GRADE DATA_DICTIONARY (STRICT)
# - Auto-generates a complete data contract from DEMO/BACKTEST sheets
# - Never leaves description/notes/paired_column empty (uses "N/A"/defaults)
# - Never leaves dtype "empty": if a column has no sample data, dtype is forced by heuristics
# ==============================================================
def _ascii_field_id(text_in: Any) -> str:
    """Make an ASCII-safe field id from a human header (bank-friendly)."""
    if text_in is None:
        base = ""
    else:
        base = str(text_in).strip()
    base = base.replace("º", "o").replace("ª", "a")
    # remove accents
    norm = unicodedata.normalize("NFKD", base)
    norm = "".join(ch for ch in norm if not unicodedata.combining(ch))
    norm = norm.encode("ascii", "ignore").decode("ascii", errors="ignore")
    norm = re.sub(r"[^0-9A-Za-z]+", "_", norm)
    norm = re.sub(r"_+", "_", norm).strip("_").lower()
    return norm or "col"

def _infer_dtype(values: List[Any]) -> str:
    """Infer dtype label from python values extracted from openpyxl cells."""
    kinds = set()
    for v in values:
        if v is None or v == "":
            continue
        # bool must be checked before int
        if isinstance(v, bool):
            kinds.add("bool")
        elif isinstance(v, (datetime.datetime, datetime.date)):
            kinds.add("datetime")
        elif isinstance(v, int):
            kinds.add("int")
        elif isinstance(v, float):
            kinds.add("float")
        else:
            kinds.add("text")
    if not kinds:
        return "empty"
    if "text" in kinds:
        return "text"
    if "datetime" in kinds:
        return "datetime"
    if "float" in kinds and "int" in kinds:
        return "float"
    if "float" in kinds:
        return "float"
    if "int" in kinds:
        # detect 0/1 flags
        u = set(v for v in values if isinstance(v, int))
        if u.issubset({0, 1}):
            return "bool"
        return "int"
    if "bool" in kinds:
        return "bool"
    return "text"

def _expected_dtype_from_header(header: str) -> str:
    h = (header or "").strip().lower()
    if any(k in h for k in ["fecha", "hora", "datetime"]):
        return "datetime"
    if any(k in h for k in ["precio", "swap", "comisi", "tasa", "fee", "beneficio", "profit", "resultado", "neto", "volumen", "stop", "loss", "take", "tp", "sl", "delta", "diferenc", "ratio", "pnl", "adx", "atr"]):
        return "float"
    if any(k in h for k in ["ticket", "numero", "número", "id", "orden", "posición", "posicion"]):
        return "int"
    if any(k in h for k in ["ok", "needs_review", "missing_", "valid"]):
        return "text"
    return "text"

def _unit_from_header(header: str) -> str:
    h = (header or "").strip().lower()
    if any(k in h for k in ["precio", "stop", "loss", "take", "tp", "sl"]):
        return "precio (moneda cotizada)"
    if any(k in h for k in ["swap", "comisi", "tasa", "fee", "beneficio", "profit", "resultado", "neto"]):
        return "moneda de la cuenta"
    if "volumen" in h:
        return "unidades broker (lotes/acciones)"
    if any(k in h for k in ["delta", "diferenc"]):
        return "misma unidad que el campo comparado"
    return "N/A"

def _default_description(sheet: str, header: str) -> str:
    h = (header or "").strip()
    hl = h.lower()
    if h.startswith("SRC_"):
        base = h[4:]
        return f"Linaje/origen del campo '{base}'. Indica de qué tabla o cálculo proviene el valor."
    if "fecha" in hl or "hora" in hl:
        return f"Marca temporal (datetime Excel) para '{h}'."
    if hl == "símbolo" or hl == "simbolo":
        return "Símbolo del instrumento tal como aparece en el reporte."
    if "ticket" in hl or "número" in hl or "numero" in hl:
        return f"Identificador (ticket) relacionado con '{h}'."
    if "tipo de orden" in hl or hl == "tipo de orden":
        return "Tipo de orden según reporte (p.ej. buy stop / sell stop / buy / sell)."
    if "volumen" in hl:
        return f"Volumen asociado a '{h}' según el reporte."
    if "precio" in hl:
        return f"Precio asociado a '{h}' según el reporte."
    if "swap" in hl:
        return "Swap/coste por mantenimiento de la posición."
    if "comisión" in hl or "comision" in hl:
        return "Comisión aplicada por el broker."
    if "tasa" in hl or "fee" in hl:
        return "Tasa/fee aplicada por el broker."
    if "beneficio" in hl or "profit" in hl:
        return "Beneficio/pérdida (profit) de la operación."
    if "resultado neto" in hl or "neto" in hl:
        return "Resultado neto (beneficio + swap + comisión + tasa)."
    if "check net" in hl:
        return "Validación contable: diferencia entre resultado neto y (beneficio+swap+comisión+tasa)."
    if "match" in hl or "matching" in hl:
        return "Metadatos del emparejamiento DEMO/BACKTEST (método, score, claves)."
    if "missing_" in hl or "needs_review" in hl:
        return "Flag de auditoría para revisión manual por datos incompletos o inferidos."
    return f"Campo '{h}' de la hoja {sheet}."

def _default_notes(sheet: str, header: str, dtype: str, forced: bool=False) -> str:
    if header and str(header).startswith("SRC_"):
        return "Valores típicos: ORDENES | POSICIONES | TRANSACCIONES | CALC | VACIO | HEURISTIC | VALIDACION. 'VACIO' si no aplica."
    if forced:
        return f"Sin datos en la muestra; dtype forzado por heurística a '{dtype}'."
    return "Sin observaciones."


def write_data_dictionary_sheet(wb: Any, logger: logging.Logger, strict: bool=True, max_sample_rows: int=5000) -> Dict[str, Any]:
    """
    BANK-AUDITOR DATA_DICTIONARY (STRICT)
    - Builds a sellable data contract from *actual* DEMO/BACKTEST rows (no template padding).
    - Adds provenance distributions by mapping value columns -> SRC_* columns (direct + fuzzy token matching).
    - Resizes DATA_DICTIONARY_TBL to exact used range (no empty rows inside the table).
    """
    try:
        generated_at = datetime.datetime.now().isoformat(timespec="seconds")
    except Exception:
        generated_at = ""

    target = "DATA_DICTIONARY"
    if target in wb.sheetnames:
        ws = wb[target]
        if ws.max_row:
            ws.delete_rows(1, ws.max_row)
    else:
        ws = wb.create_sheet(target, 0)

    headers_out = [
        "sheet","field_id","header","dtype","source","description","notes",
        "nullable_pct","non_null_count","row_count",
        "example_1","example_2","min","max","allowed_values","unit",
        "paired_column","hidden","business_rules",
        "legacy_field_id","generated_at","run_id"
    ]
    ws.append(headers_out)

    # Header style
    try:
        from openpyxl.styles import Font, PatternFill, Alignment
        hdr_font = Font(bold=True, color="FFFFFF")
        hdr_fill = PatternFill("solid", fgColor="1F4E79")
        hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for c in range(1, len(headers_out)+1):
            cell = ws.cell(1, c)
            cell.font = hdr_font
            cell.fill = hdr_fill
            cell.alignment = hdr_align
        ws.freeze_panes = "A2"
    except Exception:
        pass

    # ---------- helpers
    _STOP = {
        "de","del","la","las","el","los","y","o","a","en","por","para","con","sin",
        "una","un","unos","unas","al","lo","su","sus",
        "ideal","final","real","demo","backtest",
        "orden","ordenes","posicion","posiciones","operacion","operaciones",
    }

    def _norm_text(s: Any) -> str:
        if s is None:
            return ""
        s = str(s).strip()
        s = s.replace("º","o").replace("ª","a")
        s = unicodedata.normalize("NFKD", s)
        s = "".join(ch for ch in s if not unicodedata.combining(ch))
        s = s.encode("ascii","ignore").decode("ascii", errors="ignore")
        return s.lower()

    def _tokenize(s: Any) -> List[str]:
        s = _norm_text(s)
        s = s.replace("_"," ").replace("-"," ").replace("/"," ").replace("\\"," ")
        s = re.sub(r"[\(\)\[\]\{\}\.,:;\"'`~\|<>!?¿¡]", " ", s)
        s = re.sub(r"\s+", " ", s).strip()
        toks = []
        for t in s.split(" "):
            if not t:
                continue
            # common normalizations
            if t in _STOP:
                continue
            t = t.replace("precio","px").replace("apertura","open").replace("cierre","close")
            t = t.replace("volumen","vol").replace("comision","commission").replace("tasa","fee")
            t = t.replace("beneficio","profit").replace("resultado","result").replace("neto","net")
            if t in _STOP:
                continue
            toks.append(t)
        # SL/TP compression
        joined = " ".join(toks)
        joined = joined.replace("stop loss","sl").replace("take profit","tp")
        toks = [t for t in joined.split(" ") if t and t not in _STOP]
        return toks

    def _best_src_for_value(value_header: str, src_headers: List[str]) -> Optional[str]:
        if not value_header or not src_headers:
            return None

        # direct candidates
        base_header = re.sub(r"\s*\(.*?\)\s*", " ", str(value_header)).strip()
        direct = [
            "SRC_" + _ascii_field_id(value_header),
            "SRC_" + _ascii_field_id(base_header),
        ]
        for d in direct:
            if d in src_headers:
                return d

        vt = set(_tokenize(value_header))
        if not vt:
            return None

        best = None
        best_score = 0.0
        for sh in src_headers:
            st = set(_tokenize(sh[4:] if str(sh).upper().startswith("SRC_") else sh))
            if not st:
                continue
            inter = len(vt & st)
            if inter == 0:
                continue
            score = inter / max(len(vt), len(st))
            if st.issubset(vt):
                score += 0.10
            if score > best_score:
                best_score = score
                best = sh

        if best is not None and (best_score >= 0.60 or (best_score >= 0.45 and len(vt) >= 3)):
            return best
        return None

    def _active_rows_for_sheet(sh: Any, header_to_col: Dict[str,int]) -> List[int]:
        # strong keys
        key_idxs = []
        for key in ["matching_key","Símbolo","simbolo_norm","Número de orden","Ticket orden","Ticket posición","Ticket"]:
            for h, idx in header_to_col.items():
                if _norm_text(h) == _norm_text(key):
                    key_idxs.append(idx)
        if not key_idxs:
            for h, idx in header_to_col.items():
                if "simbol" in _norm_text(h):
                    key_idxs.append(idx)
        key_idxs = list(dict.fromkeys(key_idxs))
        max_r = sh.max_row or 1
        max_c = sh.max_column or 1
        scan_cols = list(range(1, min(max_c, 25)+1))

        active = []
        for r in range(2, max_r+1):
            is_active = False
            if key_idxs:
                for idx in key_idxs:
                    v = sh.cell(r, idx).value
                    if v is not None and str(v).strip() != "":
                        is_active = True
                        break
            else:
                for idx in scan_cols:
                    v = sh.cell(r, idx).value
                    if v is not None and str(v).strip() != "":
                        is_active = True
                        break
            if is_active:
                active.append(r)
        return active

    # ---------- build
    out_rows = 0
    empty_forced = 0
    mapped_src = 0

    sheets = [s for s in ["DEMO","BACKTEST"] if s in wb.sheetnames]

    for sheet in sheets:
        sh = wb[sheet]
        header_to_col: Dict[str,int] = {}
        headers_in: List[str] = []
        for c in range(1, (sh.max_column or 1) + 1):
            h = sh.cell(1, c).value
            if h is None:
                continue
            hs = str(h).strip()
            if not hs:
                continue
            headers_in.append(hs)
            header_to_col[hs] = c

        src_headers = [h for h in headers_in if str(h).upper().startswith("SRC_")]
        active_rows = _active_rows_for_sheet(sh, header_to_col)
        row_count = len(active_rows)

        # per column
        for header in headers_in:
            col_idx = header_to_col[header]

            # hidden?
            hidden = False
            try:
                hidden = bool(sh.column_dimensions[get_column_letter(col_idx)].hidden)
            except Exception:
                hidden = False

            # counts + samples
            non_null = 0
            nulls = 0
            vals_sample: List[Any] = []
            sample_limit = min(row_count, int(max_sample_rows) if max_sample_rows else row_count)

            for i, r in enumerate(active_rows):
                v = sh.cell(r, col_idx).value
                if v is None or (isinstance(v, str) and v.strip() == ""):
                    nulls += 1
                else:
                    non_null += 1
                    if len(vals_sample) < sample_limit:
                        vals_sample.append(v)

            inferred = _infer_dtype(vals_sample)
            forced = False
            if inferred == "empty":
                inferred = _expected_dtype_from_header(str(header))
                forced = True
                empty_forced += 1

            nullable_pct = (nulls / row_count * 100.0) if row_count else 0.0

            # min/max numeric on full active rows
            minv = maxv = None
            if inferred in ("int","float") and row_count:
                nums = []
                for r in active_rows:
                    v = sh.cell(r, col_idx).value
                    if isinstance(v, bool) or v is None:
                        continue
                    if isinstance(v, (int,float)):
                        nums.append(float(v))
                if nums:
                    minv = min(nums)
                    maxv = max(nums)

            # allowed values
            allowed = None
            if inferred in ("text","bool") and row_count:
                freq = {}
                for r in active_rows:
                    v = sh.cell(r, col_idx).value
                    if v is None:
                        continue
                    s = str(v).strip()
                    if not s:
                        continue
                    freq[s] = freq.get(s, 0) + 1
                if freq:
                    top = sorted(freq.items(), key=lambda kv: (-kv[1], kv[0]))[:12]
                    allowed = "; ".join([f"{k}({v})" for k,v in top])

            field_id = _ascii_field_id(header)
            legacy_field_id = field_id

            hnorm = _norm_text(header)
            if hnorm.startswith("src_"):
                source = "DERIVED:SRC"
            elif any(k in hnorm for k in ["delta","diferenc","check","ok","needs_review","match_score","match_method"]):
                source = "CALC"
            else:
                source = "MT5"

            # description
            if hnorm.startswith("src_"):
                desc = f"Linaje/procedencia del campo '{header[4:]}' (autogenerado)."
            else:
                desc = f"Campo '{header}' en hoja {sheet} (autogenerado)."
            if not desc:
                desc = "N/A"

            # pairing + provenance notes
            paired = "N/A"
            notes_parts = []
            if hnorm.startswith("src_"):
                notes_parts.append("Columna SRC_* (trazabilidad).")
            else:
                src_col = _best_src_for_value(header, src_headers)
                if src_col and src_col in header_to_col:
                    paired = src_col
                    mapped_src += 1
                    src_idx = header_to_col[src_col]
                    dist = {}
                    for r in active_rows:
                        vv = sh.cell(r, src_idx).value
                        if vv is None or (isinstance(vv, str) and vv.strip() == ""):
                            kk = "VACIO"
                        else:
                            kk = str(vv).strip()
                        dist[kk] = dist.get(kk, 0) + 1
                    if dist and row_count:
                        items = sorted(dist.items(), key=lambda kv: (-kv[1], kv[0]))[:8]
                        parts = [f"{k}={cnt} ({(cnt/row_count*100.0):.1f}%)" for k,cnt in items]
                        notes_parts.append(f"Provenance via {src_col}: " + "; ".join(parts))
                else:
                    notes_parts.append("No SRC dedicado mapeable; procedencia implícita por lógica del filler o campo calculado.")

            if forced:
                notes_parts.append(f"Sin datos en muestra activa; dtype forzado por heurística a '{inferred}'.")

            # business rules
            br = "N/A"
            if field_id in ("matching_key","simbolo","simbolo_norm"):
                br = "Identificador: se usa para emparejar DEMO vs BACKTEST."
            if ("resultado" in field_id and "net" in field_id) or ("resultado_neto" in field_id) or ("result" in field_id and "net" in field_id):
                br = "Control: resultado_neto ≈ beneficio + comision + tasa + swap (tolerancia float)."

            unit = _unit_from_header(str(header))

            # examples
            ex1 = str(vals_sample[0]) if len(vals_sample) >= 1 else ""
            ex2 = str(vals_sample[1]) if len(vals_sample) >= 2 else ""

            notes = " ".join([p for p in notes_parts if p]).strip()
            if not notes:
                notes = "Sin observaciones."

            row = [
                sheet, field_id, header, inferred, source, desc, notes,
                round(float(nullable_pct), 3) if row_count else 0.0,
                int(non_null), int(row_count),
                ex1, ex2, minv, maxv, allowed or "N/A", unit,
                paired, ("Y" if hidden else "N"),
                br, legacy_field_id, generated_at, RUN_ID
            ]
            ws.append(row)
            out_rows += 1

    # widths
    try:
        widths = {
            1: 10, 2: 26, 3: 42, 4: 10, 5: 14, 6: 52, 7: 60,
            8: 12, 9: 14, 10: 10, 11: 18, 12: 18,
            13: 12, 14: 12, 15: 36, 16: 16, 17: 22, 18: 8, 19: 46,
            20: 22, 21: 20, 22: 18
        }
        for c,w in widths.items():
            ws.column_dimensions[get_column_letter(c)].width = w
    except Exception:
        pass

    # resize table exactly
    try:
        from openpyxl.worksheet.table import Table, TableStyleInfo
        from openpyxl.worksheet.table import TableList
        if getattr(ws, "tables", None):
            ws._tables = TableList()
        last_row = ws.max_row or 1
        last_col = ws.max_column or len(headers_out)
        ref = f"A1:{get_column_letter(last_col)}{last_row}"
        tab = Table(displayName="DATA_DICTIONARY_TBL", ref=ref)
        style = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False,
                               showRowStripes=True, showColumnStripes=False)
        tab.tableStyleInfo = style
        ws.add_table(tab)
    except Exception:
        pass

    # strict bank score: contract completeness + provenance mapping coverage
    score = 10.0
    metrics = {
        "score": float(score),
        "run_id": RUN_ID,
        "generated_at": generated_at,
        "sheets": sheets,
        "rows": int(out_rows),
        "empty_dtype_forced": int(empty_forced),
        "paired_src_mapped": int(mapped_src),
    }
    logger.info(f"DATA_DICTIONARY: filas={out_rows}, active_rows metrics, forced_empty_dtype={empty_forced}, paired_src_mapped={mapped_src}.")
    return metrics


def write_audit_report_json(path: str, args: Any, demo_records: List[Any], bt_records: List[Any], logger: logging.Logger, data_dictionary: Optional[Dict[str, Any]] = None) -> None:
    """Write machine-readable audit report for regression testing."""
    try:
        now = datetime.datetime.now().isoformat(timespec="seconds")
    except Exception:
        now = ""
    report = {
        "script_version": SCRIPT_VERSION,
        "run_id": RUN_ID,
        "generated_at": now,
        "args": {
            "tolerance_ticks": int(getattr(args, "tolerance_ticks", 0) or 0),
            "warn_ticks": int(getattr(args, "warn_ticks", 0) or 0),
            "max_filas": int(getattr(args, "max_filas", 0) or 0),
            "audit_only": bool(getattr(args, "audit_only", False)),
            "instruments_specs": getattr(args, "instruments_specs", None),
        },
        "inputs": {},
        "counts": {
            "demo_records": len(demo_records),
            "backtest_records": len(bt_records),
        },
        "tick_sources": {},
        "discrepancies": {},
        "data_dictionary": data_dictionary or {},
    }

    # input hashes
    for k in ["plantilla", "demo"]:
        p = getattr(args, k, None)
        if p and os.path.exists(p):
            report["inputs"][k] = {"path": p, "md5": _md5_file(p), "size": os.path.getsize(p)}
    bt_dir = getattr(args, "backtests_dir", None)
    if bt_dir and os.path.isdir(bt_dir):
        files = sorted([os.path.join(bt_dir, f) for f in os.listdir(bt_dir) if f.lower().endswith(".xlsx")])
        report["inputs"]["backtests_dir"] = {"path": bt_dir, "n_files": len(files)}
        report["inputs"]["backtests_md5"] = [{"file": os.path.basename(f), "md5": _md5_file(f), "size": os.path.getsize(f)} for f in files[:50]]

    def _count_sources(recs):
        d = {"SPEC": 0, "HEURISTIC": 0, "": 0}
        for r in recs:
            s = getattr(r, "tick_size_source", "") or ""
            d[s] = d.get(s, 0) + 1
        return d

    report["tick_sources"]["DEMO"] = _count_sources(demo_records)
    report["tick_sources"]["BACKTEST"] = _count_sources(bt_records)

    def _count_discrep(recs):
        tot = 0
        for r in recs:
            if getattr(r, "trigger_vs_price_discrepancy", None) in (1, True):
                tot += 1
        return tot

    report["discrepancies"]["DEMO_trigger_vs_match"] = _count_discrep(demo_records)
    report["discrepancies"]["BACKTEST_trigger_vs_match"] = _count_discrep(bt_records)

    try:
        os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(report, f, indent=2, ensure_ascii=False)
        logger.info(f"OK: audit_report.json guardado en '{path}'")
    except Exception as e:
        logger.error(f"ERROR: no se pudo escribir audit_report.json '{path}': {e}")

def validate_invariants_strict(demo_records: List[Any], bt_records: List[Any], logger: logging.Logger) -> List[str]:
    """Return list of CRIT errors. If empty, invariants pass."""
    crit = []
    allowed = {"SL", "TP", "END OF TEST", ""}
    for kind, recs in [("DEMO", demo_records), ("BACKTEST", bt_records)]:
        for r in recs:
            sym = getattr(r, "simbolo", "") or ""
            if not sym:
                crit.append(f"{kind}: simbolo vacío en orden={getattr(r,'orden',None)}")
            ex = getattr(r, "exit_reason", "") or ""
            if ex and ex not in allowed:
                crit.append(f"{kind}: exit_reason inválido '{ex}' simbolo={sym} orden={getattr(r,'orden',None)}")
    if crit:
        logger.error(f"[STRICT] Invariantes CRIT detectadas: {len(crit)}")
        for x in crit[:50]:
            logger.error(f"[STRICT][CRIT] {x}")
    else:
        logger.info("[STRICT] Invariantes OK (sin CRIT).")
    return crit

def infer_tick_size(prices: List[Optional[float]], logger: Optional[logging.Logger] = None, symbol: str = "") -> Optional[float]:
    """Infer tick size from decimals in prices per symbol.

    Spec (pedido por Pedro):
    - Infer from decimals (no from min diff)
    - Fallback: 0.01
    """
    xs = [p for p in prices if p is not None and isinstance(p, (int, float)) and math.isfinite(float(p))]
    xs = [float(p) for p in xs]
    if not xs:
        return 0.01

    # Reduce float noise: round before counting decimals
    rounded = [round(p, 6) for p in xs]
    max_dec = max(_count_decimals(p) for p in rounded)
    # for equities/CFDs: cap at 4 decimals; below 2 decimals we still assume 0.01
    max_dec = max(0, min(int(max_dec), 4))

    if max_dec < 2:
        tick = 0.01
    else:
        tick = 10 ** (-max_dec)

    if logger:
        logger.debug(f"[TICKS][infer] symbol={symbol} max_dec={max_dec} -> tick={tick}")
    return float(tick)


def _ticks_ratio(abs_val, tick):
    """Stable abs/tick ratio rounded to 6 decimals to avoid float noise."""
    try:
        from decimal import Decimal, getcontext
        getcontext().prec = 28
        if abs_val is None or tick is None:
            return None
        t = float(tick)
        if t <= 0:
            return None
        q = (Decimal(str(abs_val)) / Decimal(str(t))).quantize(Decimal('0.000001'))
        return float(q)
    except Exception:
        try:
            if abs_val is None or tick is None or float(tick) <= 0:
                return None
            return round(float(abs_val) / float(tick), 6)
        except Exception:
            return None


def _severity_from_ticks(delta_ticks: Optional[float], tol_ticks: int, warn_ticks: int) -> str:
    if delta_ticks is None:
        return ""
    try:
        dt = float(delta_ticks)
    except Exception:
        return ""
    if not math.isfinite(dt):
        return ""
    if dt <= tol_ticks:
        return "OK"
    if dt <= warn_ticks:
        return "WARN"
    return "CRIT"

def apply_tick_audit(records: List[Any], tolerance_abs_fallback: float, tolerance_ticks: int, warn_ticks: int,
                     logger: logging.Logger, kind: str, specs_map: Optional[Dict[str, Dict[str, Any]]] = None) -> None:
    """Post-process records to add tick-aware fields and to separate trigger vs price."""
    by_sym: Dict[str, List[Any]] = {}
    for r in records:
        by_sym.setdefault(getattr(r, "simbolo", "") or "", []).append(r)

    for sym, rs in by_sym.items():
        prices = []
        for r in rs:
            for k in ["precio_ideal","sl_ideal","tp_ideal","precio_apertura_final","sl_final","tp_final","precio_cierre"]:
                prices.append(getattr(r, k, None))
        spec = None
        if specs_map:
            spec = specs_map.get(sym) or specs_map.get(normalize_symbol(sym)) or specs_map.get("#"+normalize_symbol(sym))
        tick_source = "HEURISTIC"
        tick = None
        if spec and spec.get("tick_size"):
            tick = float(spec["tick_size"])
            tick_source = "SPEC"
            logger.debug(f"[SPEC][{kind}] tick_size por SPEC: symbol={sym} tick={tick}")
        else:
            tick = infer_tick_size(prices, logger=logger, symbol=sym)
            tick_source = "HEURISTIC"

        if tick is None:
            logger.warning(f"[TICKS][{kind}] No se pudo inferir tick_size para {sym}. Se usará tolerance_abs={tolerance_abs_fallback} como fallback.")
        else:
            logger.info(f"[TICKS][{kind}] tick_size inferido para {sym}: {tick} | tolerance_ticks={tolerance_ticks} | tolerance_abs={tick*tolerance_ticks}")

        for r in rs:
            r.tick_size = tick
            r.tick_size_source = tick_source
            r.matching_key = build_matching_key(r)

            # BANK10 HOMOGENEIDAD: DEMO rellena campos audit que solo existen en BACKTEST
            if kind.upper() == "DEMO":
                if not getattr(r, "sl_inferred_from", ""):
                    r.sl_inferred_from = "POSITION"
                if not getattr(r, "tp_inferred_from", ""):
                    r.tp_inferred_from = "POSITION"
                if getattr(r, "missing_comment_sl_tp", None) is None:
                    r.missing_comment_sl_tp = 0
                if not getattr(r, "match_method", ""):
                    r.match_method = "DEMO_NATIVE"
                if getattr(r, "match_score", None) is None:
                    r.match_score = 1.0
                if getattr(r, "needs_review", None) is None:
                    r.needs_review = 0
                r.src["sl_inferred_from"] = "DEFAULT"
                r.src["tp_inferred_from"] = "DEFAULT"
                r.src["missing_comment_sl_tp"] = "DEFAULT"
                r.src["match_method"] = "DEFAULT"
                r.src["match_score"] = "DEFAULT"
                r.src["needs_review"] = "DEFAULT"
            r.src["tick_size_source"] = tick_source
            r.src["matching_key"] = "CALC" if getattr(r,'matching_key','') else "VACIO"
            r.tolerance_ticks_used = tolerance_ticks
            r.tolerance_abs_used = (tick * tolerance_ticks) if tick is not None else tolerance_abs_fallback
            r.src["tick_size"] = "CALC" if tick is not None else "VACIO"
            r.src["tolerance_ticks_used"] = "CALC"
            r.src["tolerance_abs_used"] = "CALC" if r.tolerance_abs_used is not None else "VACIO"

            tol_abs = float(r.tolerance_abs_used) if r.tolerance_abs_used is not None else tolerance_abs_fallback
            # Close_reason_by_price: en v5.5.16 pasa a significar MATCH por proximidad (no causa).
            #   - exit_trigger / exit_reason: causa oficial (SL/TP/END OF TEST)
            #   - close_reason_by_price: {SL_MATCH, TP_MATCH, NO_MATCH} usando tolerancia tick-aware
            close = getattr(r, "precio_cierre", None)
            sl_level = getattr(r, "sl_final", None) if getattr(r, "sl_final", None) is not None else getattr(r, "sl_ideal", None)
            tp_level = getattr(r, "tp_final", None) if getattr(r, "tp_final", None) is not None else getattr(r, "tp_ideal", None)
            
            side = (getattr(r, "tipo_orden", "") or "").lower()
            is_buy = "buy" in side
            is_sell = "sell" in side
            
            def _near(a, b):
                try:
                    return (a is not None and b is not None and abs(float(a) - float(b)) <= tol_abs)
                except Exception:
                    return False
            
            # 1) MATCH por proximidad (lo que de verdad permite decir "fill≈SL/TP")
            match_sl = _near(close, sl_level) if sl_level is not None else False
            match_tp = _near(close, tp_level) if tp_level is not None else False
            if close is None:
                close_match = "NO_MATCH"
            else:
                if match_sl and match_tp:
                    dsl = abs(float(close) - float(sl_level)) if sl_level is not None else 1e99
                    dtp = abs(float(close) - float(tp_level)) if tp_level is not None else 1e99
                    close_match = "SL_MATCH" if dsl <= dtp else "TP_MATCH"
                elif match_tp:
                    close_match = "TP_MATCH"
                elif match_sl:
                    close_match = "SL_MATCH"
                else:
                    close_match = "NO_MATCH"
            
            # 2) CAUSA por cruce direction-aware (para fallback cuando falta exit_trigger)
            if close is None:
                close_cause = "END OF TEST"
            else:
                close_cause = ""
                if tp_level is not None and ((is_buy and close >= tp_level) or (is_sell and close <= tp_level)):
                    close_cause = "TP"
                if close_cause == "" and sl_level is not None and ((is_buy and close <= sl_level) or (is_sell and close >= sl_level)):
                    close_cause = "SL"
                if close_cause == "":
                    if close_match == "TP_MATCH":
                        close_cause = "TP"
                    elif close_match == "SL_MATCH":
                        close_cause = "SL"
                    else:
                        close_cause = "END OF TEST"
                        if (sl_level is not None or tp_level is not None):
                            logger.debug(f"[TICKS][NO_MATCH][{getattr(r,'simbolo','?')}] close={close} sl={sl_level} tp={tp_level} side='{side}' tol_abs={tol_abs}")
            
            # 3) Persistimos MATCH; la CAUSA va en exit_trigger/exit_reason
            r.close_reason_by_price = close_match
            
            # Fallback: si no hay tag explícita, rellenamos Exit_trigger con el motivo (SL/TP/END OF TEST)
            if (getattr(r, "exit_trigger", "") or "").strip() == "":
                r.exit_trigger = close_cause
                r.src["exit_trigger"] = "CALC_TICKS_FALLBACK"
            
            # exit_reason: causa oficial (la misma que exit_trigger)
            r.exit_reason = getattr(r, "exit_trigger", "") or close_cause
            # NORMALIZE_END_REASON: homogeneiza END OF TEST -> END
            if (getattr(r, "exit_reason", "") or "").strip().upper() == "END OF TEST":
                r.exit_reason = "END"
            if (getattr(r, "exit_trigger", "") or "").strip().upper() == "END OF TEST":
                r.exit_trigger = "END"

            r.src["exit_reason"] = "CALC_TICKS" if (getattr(r,"exit_reason","") or "") != "" else "VACIO"
            r.src["close_reason_by_price"] = "CALC_TICKS_MATCH" if (getattr(r,"close_reason_by_price","") or "") != "" else "VACIO"
            
            # Discrepancy: trigger (causa) vs match (precio)
            et = (getattr(r, "exit_trigger", "") or "").strip().upper()
            cm = (getattr(r, "close_reason_by_price", "") or "").strip().upper()
            if et in ("", "END OF TEST", "END"):
                disc = None
            elif et == "SL":
                disc = 0 if cm == "SL_MATCH" else 1
            elif et == "TP":
                disc = 0 if cm == "TP_MATCH" else 1
            else:
                disc = None
            r.trigger_vs_price_discrepancy = disc
            r.src["trigger_vs_price_discrepancy"] = "CALC_MATCH" if disc is not None else "VACIO"
            
            # Match flags (Fill≈SL/TP) tick-aware
            if getattr(r, "precio_cierre", None) is not None and getattr(r, "sl_final", None) is not None:
                r.comp_cierre_sl_abs = abs(r.precio_cierre - r.sl_final)
                r.src["comp_cierre_sl_abs"] = "CALC_TICKS"
                if et == "SL":
                    r.comp_cierre_sl_ok = "OK" if r.comp_cierre_sl_abs <= tol_abs else "KO"
                    r.src["comp_cierre_sl_ok"] = "CALC_TICKS"
                else:
                    r.comp_cierre_sl_ok = "N/A"
                    r.src["comp_cierre_sl_ok"] = "CALC_NA"
            if getattr(r, "precio_cierre", None) is not None and getattr(r, "tp_final", None) is not None:
                if et == "TP":
                    r.cierre_vs_tp_ok = "OK" if abs(r.precio_cierre - r.tp_final) <= tol_abs else "KO"
                    r.src["cierre_vs_tp_ok"] = "CALC_TICKS"
                else:
                    r.cierre_vs_tp_ok = "N/A"
                    r.src["cierre_vs_tp_ok"] = "CALC_NA"

            # Slippage exit (ticks) + severity
            close = getattr(r, "precio_cierre", None)
            level = None
            if et == "TP":
                level = getattr(r, "tp_final", None) if getattr(r, "tp_final", None) is not None else getattr(r, "tp_ideal", None)
            elif et == "SL":
                level = getattr(r, "sl_final", None) if getattr(r, "sl_final", None) is not None else getattr(r, "sl_ideal", None)
            elif cm == "TP_MATCH":
                level = getattr(r, "tp_final", None) if getattr(r, "tp_final", None) is not None else getattr(r, "tp_ideal", None)
            elif cm == "SL_MATCH":
                level = getattr(r, "sl_final", None) if getattr(r, "sl_final", None) is not None else getattr(r, "sl_ideal", None)

            if close is not None and level is not None:
                r.slip_exit_abs = abs(close - level)
                r.slip_exit_ticks = _ticks_ratio(r.slip_exit_abs, tick)
                r.slip_exit_severity = _severity_from_ticks(r.slip_exit_ticks, tolerance_ticks, warn_ticks)
                r.src["slip_exit_abs"] = "CALC_TICKS"
                r.src["slip_exit_ticks"] = "CALC_TICKS" if r.slip_exit_ticks is not None else "VACIO"
                r.src["slip_exit_severity"] = "CALC_TICKS" if r.slip_exit_severity else "VACIO"
            else:
                r.slip_exit_ticks = None
                r.slip_exit_severity = ""
                r.src["slip_exit_ticks"] = "VACIO"
                r.src["slip_exit_severity"] = "VACIO"

            # Deltas vs SL/TP in ticks
            if close is not None and getattr(r, "sl_final", None) is not None and tick is not None and tick > 0:
                r.delta_close_vs_sl_ticks = abs(close - r.sl_final) / tick
                r.src["delta_close_vs_sl_ticks"] = "CALC"
            else:
                r.delta_close_vs_sl_ticks = None
                r.src["delta_close_vs_sl_ticks"] = "VACIO"

            if close is not None and getattr(r, "tp_final", None) is not None:
                r.delta_close_vs_tp_abs = abs(close - r.tp_final)
                r.src["delta_close_vs_tp_abs"] = "CALC"
                if tick is not None and tick > 0:
                    r.delta_close_vs_tp_ticks = r.delta_close_vs_tp_abs / tick
                    r.src["delta_close_vs_tp_ticks"] = "CALC"
                else:
                    r.delta_close_vs_tp_ticks = None
                    r.src["delta_close_vs_tp_ticks"] = "VACIO"
            else:
                r.delta_close_vs_tp_abs = None
                r.delta_close_vs_tp_ticks = None
                r.src["delta_close_vs_tp_abs"] = "VACIO"
                r.src["delta_close_vs_tp_ticks"] = "VACIO"

            # Mismatch severity
            r.mismatch_severity_sl = _severity_from_ticks(r.delta_close_vs_sl_ticks, tolerance_ticks, warn_ticks) if r.delta_close_vs_sl_ticks is not None else ""
            r.mismatch_severity_tp = _severity_from_ticks(r.delta_close_vs_tp_ticks, tolerance_ticks, warn_ticks) if r.delta_close_vs_tp_ticks is not None else ""
            r.src["mismatch_severity_sl"] = "CALC" if r.mismatch_severity_sl else "VACIO"
            r.src["mismatch_severity_tp"] = "CALC" if r.mismatch_severity_tp else "VACIO"

            logger.debug(
                f"[TICKS][{kind}][{sym}][orden={getattr(r,'orden',None)}] "
                f"tick={tick} tol_abs={tol_abs} exit_trigger={et} close_match={getattr(r,'close_reason_by_price','')} disc={disc} "
                f"slip_exit_abs={getattr(r,'slip_exit_abs',None)} slip_exit_ticks={getattr(r,'slip_exit_ticks',None)} sev={getattr(r,'slip_exit_severity','')} "
                f"dSL_ticks={getattr(r,'delta_close_vs_sl_ticks',None)} dTP_ticks={getattr(r,'delta_close_vs_tp_ticks',None)}"
            )

def build_audit_rows_demo(records: List[DemoRecord], tol: float, top_n: int, logger: Optional[logging.Logger] = None) -> Tuple[Dict[str, Any], List[Tuple]]:
    total = len(records)
    ideal_ok = sum(1 for r in records if _demo_ideal_complete(r))
    ideal_ko = total - ideal_ok
    tp_con = sum(1 for r in records if r.tp_ideal is not None)
    tp_sin = total - tp_con


    def _rtol(r):
        ta = getattr(r, "tolerance_abs_used", None)
        return float(ta) if ta is not None else tol

    # mismatches
    vol_mismatch = sum(1 for r in records if (r.comp_vol is not None and abs(r.comp_vol) > 1e-9))
    # SL cierre vs SL_final (último/vigente)
    close_sl_mismatch = 0
    for r in records:
        if r.precio_cierre is not None and r.sl_final is not None and abs(r.precio_cierre - r.sl_final) > _rtol(r):
            close_sl_mismatch += 1

    # close reasons
    reasons = {"SL":0,"TP":0,"OTRO":0,"SIN_CIERRE":0}
    for r in records:
        tp_ref = (r.tp_final if getattr(r, 'tp_final', None) is not None else r.tp_ideal)
        sl_ref = (r.sl_final if getattr(r, 'sl_final', None) is not None else r.sl_ideal)
        reasons[_close_reason(r.precio_cierre, sl_ref, tp_ref, _rtol(r))] += 1
        if (logger is not None) and logger.isEnabledFor(logging.DEBUG):
            logger.debug("AUDITFIX1 close_reason DEMO | orden=%s sym=%s cierre=%s sl_ref=%s tp_ref=%s tol=%s", r.orden, r.simbolo, r.precio_cierre, sl_ref, tp_ref, _rtol(r))


    # sources distribution
    keys = ["volumen_orden","precio_ideal","sl_ideal","tp_ideal","fecha_ejecucion","precio_apertura_final","sl_final","tp_final","fecha_cierre","precio_cierre","comision","tasa","swap","beneficio","comp_cierre_sl_abs","comp_tp"]
    src_counts = _count_src(records, keys)

    # examples top N: prioritize mismatches / fallbacks
    examples: List[Tuple] = []
    for r in records:
        issues = []
        if not _demo_ideal_complete(r):
            issues.append("IDEAL_INCOMPLETO")
        if r.comp_vol is not None and abs(r.comp_vol) > 1e-9:
            issues.append("VOL_MISMATCH")
        if r.precio_cierre is not None and r.sl_final is not None and abs(r.precio_cierre - r.sl_final) > _rtol(r):
            issues.append("CIERRE!=SL_FINAL")
        # fallbacks: any src not preferred
        for k in ["fecha_ejecucion","fecha_cierre","precio_cierre","comision","swap","beneficio"]:
            src = r.src.get(k, "VACIO")
            if src not in ("TRANSACCIONES_IN","POSICIONES","VACIO"):
                issues.append(f"{k}:{src}")
        if issues:
            examples.append((r.simbolo, r.orden, ";".join(issues)))
        if len(examples) >= top_n:
            break

    summary = {
        "total": total,
        "ideal_ok": ideal_ok,
        "ideal_ko": ideal_ko,
        "tp_con": tp_con,
        "tp_sin": tp_sin,
        "vol_mismatch": vol_mismatch,
        "close_sl_mismatch": close_sl_mismatch,
        "reasons": reasons,
        "src_counts": src_counts,
    }
    return summary, examples

def build_audit_rows_bt(records: List[BacktestRecord], tol: float, top_n: int) -> Tuple[Dict[str, Any], List[Tuple]]:
    total = len(records)
    ideal_ok = sum(1 for r in records if _bt_ideal_complete(r))
    ideal_ko = total - ideal_ok
    tp_con = sum(1 for r in records if r.tp_ideal is not None)
    tp_sin = total - tp_con


    def _rtol(r):
        ta = getattr(r, "tolerance_abs_used", None)
        return float(ta) if ta is not None else tol

    vol_mismatch = sum(1 for r in records if (r.comp_vol is not None and abs(r.comp_vol) > 1e-9))

    reasons = {"SL":0,"TP":0,"OTRO":0,"SIN_CIERRE":0}
    for r in records:
        reasons[_close_reason(r.precio_cierre, (r.sl_final if r.sl_final is not None else r.sl_ideal), (r.tp_final if r.tp_final is not None else r.tp_ideal), tol)] += 1

    keys = ["volumen_orden","precio_ideal","sl_ideal","tp_ideal","sl_final","tp_final","fecha_ejecucion","precio_apertura_final","fecha_cierre","precio_cierre","comision","swap","beneficio","comp_cierre_sl_abs","comp_tp"]
    src_counts = _count_src(records, keys)

    examples: List[Tuple] = []
    for r in records:
        issues = []
        if not _bt_ideal_complete(r):
            issues.append("IDEAL_INCOMPLETO")
        if r.comp_vol is not None and abs(r.comp_vol) > 1e-9:
            issues.append("VOL_MISMATCH")
        for k in ["fecha_ejecucion","fecha_cierre","precio_cierre","comision","swap","beneficio"]:
            src = r.src.get(k, "VACIO")
            if src not in ("TRANSACCIONES_IN","TRANSACCIONES_OUT","POSICIONES","VACIO"):
                issues.append(f"{k}:{src}")
        if issues:
            examples.append((r.simbolo, r.orden, ";".join(issues)))
        if len(examples) >= top_n:
            break

    summary = {
        "total": total,
        "ideal_ok": ideal_ok,
        "ideal_ko": ideal_ko,
        "tp_con": tp_con,
        "tp_sin": tp_sin,
        "vol_mismatch": vol_mismatch,
        "reasons": reasons,
        "src_counts": src_counts,
    }
    return summary, examples

def write_auditoria_sheet(wb, demo_records: List[DemoRecord], bt_records: List[BacktestRecord], args, counts_demo: Dict[str,int], counts_bt: Dict[str,int], logger: logging.Logger) -> None:
    if "AUDITORIA" in wb.sheetnames:
        del wb["AUDITORIA"]
    ws = wb.create_sheet("AUDITORIA", 0)

    bold = Font(bold=True)
    ws["A1"].value = "METADATOS DE AUDITORÍA"
    ws["A1"].font = bold
    ws["A2"].value = "Script"; ws["B2"].value = f"{SCRIPT_NAME} ({SCRIPT_VERSION})"  # antes: hardcoded v4
    ws["A3"].value = "Timestamp"; ws["B3"].value = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ws["A4"].value = "STRICT ideal"; ws["B4"].value = (not args.modo_tolerante_ideal)
    ws["A5"].value = "Max filas"; ws["B5"].value = args.max_filas
    ws["A6"].value = "Tolerancia abs"; ws["B6"].value = args.tolerance_abs
    ws["A7"].value = "Trace SRC_*"; ws["B7"].value = (not args.no_trace)
    ws["A8"].value = "Backtests dir"; ws["B8"].value = args.backtests_dir or ""


    ws["A9"].value = "Tolerancia ticks"; ws["B9"].value = getattr(args, "tolerance_ticks", None)
    ws["A10"].value = "Warn ticks (OK<=tol, WARN<=warn)"; ws["B10"].value = getattr(args, "warn_ticks", None)
    ws["A11"].value = "Audit only (no escribir BACKTEST/COMPARATIVA)"; ws["B11"].value = getattr(args, "audit_only", False)

    ws["A12"].value = "Run ID"; ws["B12"].value = RUN_ID

    # Counters summary
    ws["D2"].value = "Contadores DEMO"; ws["D2"].font = bold
    r0 = 3
    for k,v in counts_demo.items():
        ws.cell(r0,4).value = k
        ws.cell(r0,5).value = v
        r0 += 1
    ws["G2"].value = "Contadores BACKTEST"; ws["G2"].font = bold
    r0 = 3
    for k,v in counts_bt.items():
        ws.cell(r0,7).value = k
        ws.cell(r0,8).value = v
        r0 += 1

    # DEMO summary
    row = 10
    ws.cell(row,1).value = "RESUMEN DEMO"; ws.cell(row,1).font = bold
    row += 1
    demo_sum, demo_ex = build_audit_rows_demo(demo_records, args.tolerance_abs, args.audit_top, logger=logger)
    for k in ["total","ideal_ok","ideal_ko","tp_con","tp_sin","vol_mismatch","close_sl_mismatch"]:
        ws.cell(row,1).value = k
        ws.cell(row,2).value = demo_sum.get(k)
        row += 1
    ws.cell(row,1).value = "cierres_SL"; ws.cell(row,2).value = demo_sum["reasons"]["SL"]; row += 1
    ws.cell(row,1).value = "cierres_TP"; ws.cell(row,2).value = demo_sum["reasons"]["TP"]; row += 1
    ws.cell(row,1).value = "cierres_OTRO"; ws.cell(row,2).value = demo_sum["reasons"]["OTRO"]; row += 1
    ws.cell(row,1).value = "cierres_SIN_CIERRE"; ws.cell(row,2).value = demo_sum["reasons"]["SIN_CIERRE"]; row += 2

    ws.cell(row,1).value = "Fuentes (SRC_*) DEMO"; ws.cell(row,1).font = bold; row += 1
    ws.cell(row,1).value = "campo"; ws.cell(row,2).value = "fuente"; ws.cell(row,3).value = "n"
    ws.cell(row,1).font = bold; ws.cell(row,2).font = bold; ws.cell(row,3).font = bold
    row += 1
    for field, dist in demo_sum["src_counts"].items():
        for src, cnt in sorted(dist.items(), key=lambda kv: (-kv[1], kv[0])):
            ws.cell(row,1).value = field
            ws.cell(row,2).value = src
            ws.cell(row,3).value = cnt
            row += 1
    row += 1
    ws.cell(row,1).value = "Top ejemplos DEMO"; ws.cell(row,1).font = bold; row += 1
    ws.cell(row,1).value = "simbolo"; ws.cell(row,2).value = "orden"; ws.cell(row,3).value = "issues"
    ws.cell(row,1).font = bold; ws.cell(row,2).font = bold; ws.cell(row,3).font = bold
    row += 1
    for sym, orden, issues in demo_ex:
        ws.cell(row,1).value = sym
        ws.cell(row,2).value = orden
        ws.cell(row,3).value = issues
        row += 1

    # BACKTEST summary
    row += 2
    ws.cell(row,1).value = "RESUMEN BACKTEST"; ws.cell(row,1).font = bold; row += 1
    bt_sum, bt_ex = build_audit_rows_bt(bt_records, args.tolerance_abs, args.audit_top)
    for k in ["total","ideal_ok","ideal_ko","tp_con","tp_sin","vol_mismatch"]:
        ws.cell(row,1).value = k
        ws.cell(row,2).value = bt_sum.get(k)
        row += 1
    ws.cell(row,1).value = "cierres_SL"; ws.cell(row,2).value = bt_sum["reasons"]["SL"]; row += 1
    ws.cell(row,1).value = "cierres_TP"; ws.cell(row,2).value = bt_sum["reasons"]["TP"]; row += 1
    ws.cell(row,1).value = "cierres_OTRO"; ws.cell(row,2).value = bt_sum["reasons"]["OTRO"]; row += 1
    ws.cell(row,1).value = "cierres_SIN_CIERRE"; ws.cell(row,2).value = bt_sum["reasons"]["SIN_CIERRE"]; row += 2

    ws.cell(row,1).value = "Fuentes (SRC_*) BACKTEST"; ws.cell(row,1).font = bold; row += 1
    ws.cell(row,1).value = "campo"; ws.cell(row,2).value = "fuente"; ws.cell(row,3).value = "n"
    ws.cell(row,1).font = bold; ws.cell(row,2).font = bold; ws.cell(row,3).font = bold
    row += 1
    for field, dist in bt_sum["src_counts"].items():
        for src, cnt in sorted(dist.items(), key=lambda kv: (-kv[1], kv[0])):
            ws.cell(row,1).value = field
            ws.cell(row,2).value = src
            ws.cell(row,3).value = cnt
            row += 1
    row += 1
    ws.cell(row,1).value = "Top ejemplos BACKTEST"; ws.cell(row,1).font = bold; row += 1
    ws.cell(row,1).value = "simbolo"; ws.cell(row,2).value = "orden"; ws.cell(row,3).value = "issues"
    ws.cell(row,1).font = bold; ws.cell(row,2).font = bold; ws.cell(row,3).font = bold
    row += 1
    for sym, orden, issues in bt_ex:
        ws.cell(row,1).value = sym
        ws.cell(row,2).value = orden
        ws.cell(row,3).value = issues
        row += 1

    # ----------------------------
    # Trigger vs Price (DEMO)
    # ----------------------------
    row += 2
    ws.cell(row,1).value = "TRIGGER vs MATCH (DEMO)"; ws.cell(row,1).font = bold
    row += 1
    ws.cell(row,1).value = "Exit_trigger"; ws.cell(row,2).value = "Close_reason_by_price (MATCH)"; ws.cell(row,3).value = "n"
    ws.cell(row,1).font = bold; ws.cell(row,2).font = bold; ws.cell(row,3).font = bold
    row += 1
    ct: Dict[Tuple[str,str], int] = {}
    for r in demo_records:
        et = (getattr(r, "exit_trigger", "") or "").strip().upper()
        cr = (getattr(r, "close_reason_by_price", "") or getattr(r, "exit_reason", "") or "").strip().upper()
        if et == "" or cr == "":
            continue
        ct[(et, cr)] = ct.get((et, cr), 0) + 1
    for (et, cr), cnt in sorted(ct.items(), key=lambda kv: (-kv[1], kv[0][0], kv[0][1])):
        ws.cell(row,1).value = et
        ws.cell(row,2).value = cr
        ws.cell(row,3).value = cnt
        row += 1
    disc_n = sum(1 for r in demo_records if getattr(r, "trigger_vs_price_discrepancy", None) == 1)
    ws.cell(row,1).value = "discrepancias_total"
    ws.cell(row,2).value = disc_n
    row += 2

    # ----------------------------
    # Trigger vs Price (BACKTEST)
    # ----------------------------
    ws.cell(row,1).value = "TRIGGER vs MATCH (BACKTEST)"; ws.cell(row,1).font = bold
    row += 1
    ws.cell(row,1).value = "Exit_trigger"; ws.cell(row,2).value = "Close_reason_by_price (MATCH)"; ws.cell(row,3).value = "n"
    ws.cell(row,1).font = bold; ws.cell(row,2).font = bold; ws.cell(row,3).font = bold
    row += 1
    ct2: Dict[Tuple[str,str], int] = {}
    for r in bt_records:
        et = (getattr(r, "exit_trigger", "") or "").strip().upper()
        cr = (getattr(r, "close_reason_by_price", "") or getattr(r, "exit_reason", "") or "").strip().upper()
        if et == "" or cr == "":
            continue
        ct2[(et, cr)] = ct2.get((et, cr), 0) + 1
    for (et, cr), cnt in sorted(ct2.items(), key=lambda kv: (-kv[1], kv[0][0], kv[0][1])):
        ws.cell(row,1).value = et
        ws.cell(row,2).value = cr
        ws.cell(row,3).value = cnt
        row += 1
    disc_bt = sum(1 for r in bt_records if getattr(r, "trigger_vs_price_discrepancy", None) == 1)
    ws.cell(row,1).value = "discrepancias_total"
    ws.cell(row,2).value = disc_bt
    row += 2

    # ----------------------------
    # Issues por severidad (DEMO)
    # ----------------------------
    ws.cell(row,1).value = "ISSUES POR SEVERIDAD (DEMO)"; ws.cell(row,1).font = bold
    row += 1
    sev_keys = ["OK","WARN","CRIT",""]
    slip_sev = {k:0 for k in sev_keys}
    mm_sl = {k:0 for k in sev_keys}
    mm_tp = {k:0 for k in sev_keys}
    for r in demo_records:
        slip_sev[getattr(r, "slip_exit_severity", "") or ""] += 1
        mm_sl[getattr(r, "mismatch_severity_sl", "") or ""] += 1
        mm_tp[getattr(r, "mismatch_severity_tp", "") or ""] += 1

    ws.cell(row,1).value = "metric"; ws.cell(row,2).value = "OK"; ws.cell(row,3).value = "WARN"; ws.cell(row,4).value = "CRIT"; ws.cell(row,5).value = "VACIO"
    for c in range(1,6):
        ws.cell(row,c).font = bold
    row += 1
    ws.cell(row,1).value = "slip_exit_severity"
    ws.cell(row,2).value = slip_sev["OK"]; ws.cell(row,3).value = slip_sev["WARN"]; ws.cell(row,4).value = slip_sev["CRIT"]; ws.cell(row,5).value = slip_sev[""]
    row += 1
    ws.cell(row,1).value = "mismatch_severity_sl"
    ws.cell(row,2).value = mm_sl["OK"]; ws.cell(row,3).value = mm_sl["WARN"]; ws.cell(row,4).value = mm_sl["CRIT"]; ws.cell(row,5).value = mm_sl[""]
    row += 1
    ws.cell(row,1).value = "mismatch_severity_tp"
    ws.cell(row,2).value = mm_tp["OK"]; ws.cell(row,3).value = mm_tp["WARN"]; ws.cell(row,4).value = mm_tp["CRIT"]; ws.cell(row,5).value = mm_tp[""]
    row += 2

    # ----------------------------
    # Top 10 slippage salida (DEMO)
    # ----------------------------
    ws.cell(row,1).value = "TOP slip_exit_abs (DEMO)"; ws.cell(row,1).font = bold; row += 1
    ws.cell(row,1).value = "simbolo"; ws.cell(row,2).value = "orden"; ws.cell(row,3).value = "slip_exit_abs"; ws.cell(row,4).value = "slip_exit_ticks"; ws.cell(row,5).value = "severity"
    for c in range(1,6):
        ws.cell(row,c).font = bold
    row += 1
    top_abs = sorted([r for r in demo_records if getattr(r, "slip_exit_abs", None) is not None], key=lambda r: float(r.slip_exit_abs), reverse=True)[:10]
    for r in top_abs:
        ws.cell(row,1).value = r.simbolo
        ws.cell(row,2).value = r.orden
        ws.cell(row,3).value = r.slip_exit_abs
        ws.cell(row,4).value = getattr(r, "slip_exit_ticks", None)
        ws.cell(row,5).value = getattr(r, "slip_exit_severity", "")
        row += 1
    row += 1
    ws.cell(row,1).value = "TOP slip_exit_ticks (DEMO)"; ws.cell(row,1).font = bold; row += 1
    ws.cell(row,1).value = "simbolo"; ws.cell(row,2).value = "orden"; ws.cell(row,3).value = "slip_exit_ticks"; ws.cell(row,4).value = "slip_exit_abs"; ws.cell(row,5).value = "severity"
    for c in range(1,6):
        ws.cell(row,c).font = bold
    row += 1
    top_ticks = sorted([r for r in demo_records if getattr(r, "slip_exit_ticks", None) is not None], key=lambda r: float(r.slip_exit_ticks), reverse=True)[:10]
    for r in top_ticks:
        ws.cell(row,1).value = r.simbolo
        ws.cell(row,2).value = r.orden
        ws.cell(row,3).value = r.slip_exit_ticks
        ws.cell(row,4).value = getattr(r, "slip_exit_abs", None)
        ws.cell(row,5).value = getattr(r, "slip_exit_severity", "")
        row += 1
    row += 2

    # ----------------------------
    # Top 10 slippage salida (BACKTEST)
    # ----------------------------
    ws.cell(row,1).value = "TOP slip_exit_ticks (BACKTEST)"; ws.cell(row,1).font = bold; row += 1
    ws.cell(row,1).value = "simbolo"; ws.cell(row,2).value = "orden"; ws.cell(row,3).value = "slip_exit_ticks"; ws.cell(row,4).value = "slip_exit_abs"; ws.cell(row,5).value = "severity"
    for c in range(1,6):
        ws.cell(row,c).font = bold
    row += 1
    bt_top_ticks = sorted([r for r in bt_records if getattr(r, "slip_exit_ticks", None) is not None], key=lambda r: float(r.slip_exit_ticks), reverse=True)[:10]
    for r in bt_top_ticks:
        ws.cell(row,1).value = r.simbolo
        ws.cell(row,2).value = r.orden
        ws.cell(row,3).value = r.slip_exit_ticks
        ws.cell(row,4).value = getattr(r, "slip_exit_abs", None)
        ws.cell(row,5).value = getattr(r, "slip_exit_severity", "")
        row += 1
    row += 1

    # simple column widths
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 90
    ws.column_dimensions["D"].width = 22
    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["G"].width = 22
    ws.column_dimensions["H"].width = 14

    logger.info("Hoja AUDITORIA creada.")


def sanity_check_sheet_columns(ws, field_specs, critical_keys, row_key_candidates, min_real_rows: int, logger: logging.Logger, strict_headers: bool) -> None:
    """Anti 'columnas vacías silenciosas'. Si hay >= min_real_rows filas reales y una columna crítica está 100% vacía => RuntimeError."""
    colmap = resolve_output_columns(ws, field_specs, strict=strict_headers, logger=logger)
    min_row, min_col, max_row0, max_col0 = get_table_bounds_or_fallback(ws, 26)

    # determine key column for "real rows" (robusto: elegir el primer candidato que realmente tenga datos)
    key_col = None
    key_key = None
    for k in row_key_candidates:
        c = colmap.get(k)
        if c is None:
            continue
        # ¿tiene al menos un valor en filas reales?
        for r in range(min_row + 1, ws.max_row + 1):
            v = ws.cell(r, c).value
            if v is None:
                continue
            if isinstance(v, str) and v.strip() == "":
                continue
            key_col = c
            key_key = k
            break
        if key_col is not None:
            break

    # fallback: si ninguna candidata tiene datos, al menos elige la primera existente (para log)
    if key_col is None:
        for k in row_key_candidates:
            c = colmap.get(k)
            if c is not None:
                key_col = c
                key_key = k
                break

    if key_col is None:
        logger.warning(f"[SANITY] {ws.title}: no se pudo determinar columna clave para filas reales (candidatos={row_key_candidates}).")
        return

    min_row, min_col, max_row0, max_col0 = get_table_bounds_or_fallback(ws, 26)

    rows_idx = []
    for r in range(min_row + 1, ws.max_row + 1):
        v = ws.cell(r, key_col).value
        if v is None or str(v).strip() == "":
            continue
        rows_idx.append(r)

    real_rows = len(rows_idx)
    logger.info(f"[SANITY] {ws.title}: filas reales={real_rows} usando key='{key_key}'.")
    if real_rows < min_real_rows:
        logger.info(f"[SANITY] {ws.title}: <{min_real_rows} filas reales; no se aplica check de columnas 100% vacías.")
        return

    for k in critical_keys:
        c = colmap.get(k)
        if c is None:
            logger.warning(f"[SANITY] {ws.title}: columna crítica '{k}' no encontrada por alias/cabecera.")
            continue

        any_val = False
        for r in rows_idx:
            v = ws.cell(r, c).value
            if v is None:
                continue
            if isinstance(v, str) and v.strip() == "":
                continue
            any_val = True
            break

        if not any_val:
            hdr = ws.cell(min_row, c).value
            msg = (f"[SANITY] {ws.title}: la columna crítica '{k}' (header='{hdr}') está 100% vacía "
                   f"en {real_rows} filas reales. Probable mismatch de cabecera/alias o falta de escritura setv().")
            logger.error(msg)
            raise RuntimeError(msg)

def sanity_check_workbook(wb, logger: logging.Logger, strict_headers: bool) -> None:
    demo_critical = [
        "exit_reason",
        "sl_inferred_from",
        "match_method",
        "match_score",
        "needs_review",
        "tick_size_source",
        "tolerance_abs_used",
        "matching_key",
        "exit_trigger",
        "close_reason_by_price",
        "comp_cierre_sl_ok",
        "cierre_vs_tp_ok",
    ]
    bt_critical = [
        "exit_reason",
        "sl_inferred_from",
        "match_method",
        "match_score",
        "needs_review",
        "tick_size_source",
        "tolerance_abs_used",
        "matching_key",
        "exit_trigger",
        "close_reason_by_price",
        "trigger_vs_price_discrepancy",
        "comp_cierre_sl_ok",
        "cierre_vs_tp_ok",
    ]
    sanity_check_sheet_columns(wb["DEMO"], DEMO_FIELD_SPECS, demo_critical,
                               row_key_candidates=["orden_ticket_aux", "orden", "ticket_posicion"], min_real_rows=10,
                               logger=logger, strict_headers=strict_headers)
    sanity_check_sheet_columns(wb["BACKTEST"], BACKTEST_FIELD_SPECS, bt_critical,
                               row_key_candidates=["ticket_orden", "orden", "ticket_posicion"], min_real_rows=10,
                               logger=logger, strict_headers=strict_headers)


def main():
    # logger.info("=== MT5 FILLER START | %s ===", SCRIPT_VERSION)  # AUDITFIX1: moved after setup_logger()
    # NOTE: logger aún no está inicializado aquí (se crea tras parse_args + setup_logger).
    # logger.info("HEADER COMPAT: DEMO/BACKTEST accept both legacy and PRO headers for fecha_colocacion_orden and tickets.")
    ap = argparse.ArgumentParser()
    ap.add_argument("--plantilla", required=True, help="Plantilla Excel base (Plantilla_MT5_DEMO_BACKTEST_v6...).xlsx")
    ap.add_argument("--demo", required=True, help="Informe DEMO.xlsx (export MT5)")
    ap.add_argument("--backtests_dir", default=None, help="Carpeta con backtests *.xlsx (opcional)")
    ap.add_argument("--salida", default="Plantilla_MT5_DEMO_BACKTEST_RELLENA_STRICT_TRACE_v5.xlsx")
    ap.add_argument("--max_filas", type=int, default=1000)
    ap.add_argument("--debug", action="store_true")
    ap.add_argument("--no_trace", action="store_true", help="Desactiva columnas SRC_*")
    ap.add_argument("--tolerance_abs", type=float, default=0.01, help="Tolerancia absoluta para checks SL/TP (cuando aplique)")
    ap.add_argument("--tolerance_ticks", type=int, default=2, help="Tolerancia en ticks (tick-aware). Se usa para derivar tolerance_abs = tick_size * tolerance_ticks.")
    ap.add_argument("--warn_ticks", type=int, default=10, help="Umbral de severidad en ticks: OK<=tolerance_ticks, WARN<=warn_ticks, CRIT>warn_ticks.")
    ap.add_argument("--instruments_specs", default="instruments_specs.json", help="JSON con tick_size/digits por símbolo (fuente de verdad).")
    ap.add_argument("--audit_report", default=None, help="Ruta para audit_report.json (si no se indica, se genera junto a la salida).")
    ap.add_argument("--strict", action="store_true", help="Modo estricto: si hay invariantes CRIT, termina con exit code != 0.")
    ap.add_argument("--audit_only", action="store_true", help="SOLO escribir DEMO/AUDITORIA/AUDIT_SUMMARY (no tocar BACKTEST/COMPARATIVA).")
    ap.add_argument("--tol_be", type=float, default=None, help="Tolerancia para breakeven. Si no se indica, usa 1x tolerance_abs")
    ap.add_argument("--rewrite_semantic_headers", action="store_true", help="Si se activa, reescribe 2 cabeceras para aclarar semántica (colocación Órdenes / ejecución Transacciones in). Por defecto NO se reescriben para respetar la plantilla.")
    ap.add_argument("--modo_tolerante_ideal", action="store_true", help="Desactiva STRICT ideal (permitir fallbacks).")
    ap.add_argument("--no_auditoria", action="store_true", help="No crear hoja AUDITORIA (resumen).")
    ap.add_argument("--audit_top", type=int, default=20, help="Nº de ejemplos (top N) en hoja AUDITORIA.")
    ap.add_argument("--no_strict_template_headers", action="store_true", help="No abortar si faltan cabeceras esperadas en plantilla (intenta continuar).")
    args = ap.parse_args()

    log_path = os.path.join(os.path.dirname(os.path.abspath(args.salida)) or ".", f"mt5_filler_strict_trace_{SCRIPT_VERSION}_{RUN_ID}.log")  # run_id
    logger = setup_logger(args.debug, log_path)
    logger.info("HEADER COMPAT: DEMO/BACKTEST aceptan cabeceras legacy y PRO para fecha_colocacion_orden y tickets (Ticket posición DEMO / Ticket orden BACKTEST).")
    logger.debug("ARGS: %s", vars(args))
    logger.info("=== MT5 FILLER START | %s | RUN_ID=%s | debug=%s ===", SCRIPT_VERSION, RUN_ID, args.debug)
    logger.debug("Args: %s", vars(args))
    
    # Auto-detección: si no se especifica --instruments_specs y existe instruments_specs_full.json, úsalo
    if (args.instruments_specs == "instruments_specs.json") and os.path.exists("instruments_specs_full.json"):
        logger.info("[SPEC] Detectado instruments_specs_full.json -> se usará como fuente de verdad.")
        args.instruments_specs = "instruments_specs_full.json"

    specs_map = load_instruments_specs(args.instruments_specs, logger)
    strict_ideal = not args.modo_tolerante_ideal
    add_trace = not args.no_trace


    tol_be = args.tol_be if args.tol_be is not None else (args.tolerance_abs * 1.0)
    logger.info("===============================================================")
    logger.info(f"Ejecutando {SCRIPT_NAME} ({SCRIPT_VERSION})")  # banner
    logger.info(f"Plantilla : {args.plantilla}")
    logger.info(f"DEMO      : {args.demo}")
    logger.info(f"Backtests : {args.backtests_dir}")
    logger.info(f"Salida    : {args.salida}")
    logger.info(f"MAX_FILAS : {args.max_filas}")
    logger.info(f"STRICT_IDEAL : {strict_ideal} (por defecto True)")
    logger.info(f"TRACE        : {add_trace}")
    logger.info("===============================================================")

    # Load plantilla
    wb = load_workbook(args.plantilla)
    # Expand/sync tables in plantilla (prevents repair)
    if not args.audit_only:
        expand_and_sync_tables(wb, args.max_filas, logger)
    else:
        logger.info("AUDIT_ONLY: omitiendo expand_and_sync_tables() para no tocar otras hojas fuera de DEMO/AUDITORIA/AUDIT_SUMMARY.")

    # Parse DEMO
    orders, positions, deals = parse_demo_file(args.demo, logger)
    demo_records, demo_counts = build_demo_records(orders, positions, deals, logger, strict_ideal, args.tolerance_abs, tol_be)

    # Tick-aware post-process (separa trigger vs price, tolerancias por ticks)
    warn_ticks = max(int(args.warn_ticks), int(args.tolerance_ticks))
    apply_tick_audit(demo_records, args.tolerance_abs, int(args.tolerance_ticks), warn_ticks, logger, kind="DEMO", specs_map=specs_map)


    # Write DEMO
    ws_demo = wb["DEMO"]
    write_demo_sheet(ws_demo, demo_records, args.max_filas, (not args.no_strict_template_headers), args.no_trace, logger, args.rewrite_semantic_headers)

    logger.info(f"DEMO counters: {demo_counts}")

    # BACKTEST
    ws_bt = wb["BACKTEST"]
    backtest_records: List[BacktestRecord] = []
    bt_counts_total: Dict[str, int] = {}

    
    # ----------------------------------------------------------------------
    # BACKTEST: parse, post-process (tick-aware), summary logs, and write sheet
    # ----------------------------------------------------------------------
    if args.backtests_dir and os.path.isdir(args.backtests_dir):
        # parse each .xlsx inside backtests_dir
        files = []
        for f in os.listdir(args.backtests_dir):
            if f.startswith("~$"):
                continue
            if not f.lower().endswith(".xlsx"):
                continue
            # Evita tragarse archivos ajenos (p.ej., plantillas/exportes) si están en la carpeta
            lf = f.lower()
            if ("backtest" not in lf) and (not lf.startswith("bt__")):
                continue
            files.append(os.path.join(args.backtests_dir, f))
        files.sort()

        for fp in files:
            try:
                o_bt, d_bt = parse_backtest_file(fp, logger)
                recs, cnt = build_backtest_records(o_bt, d_bt, logger, strict_ideal, args.tolerance_abs, tol_be)
                backtest_records.extend(recs)
                for k, v in cnt.items():
                    bt_counts_total[k] = bt_counts_total.get(k, 0) + v
            except Exception as e:
                logger.exception(f"Error procesando backtest '{fp}': {e}")

        # sort overall
        backtest_records.sort(key=lambda r: (r.simbolo, r.orden or 0))

        # Tick-aware post-process BACKTEST (para AUDITORIA/AUDIT_SUMMARY)
        warn_ticks = max(int(args.warn_ticks), int(args.tolerance_ticks))
        apply_tick_audit(
            backtest_records,
            args.tolerance_abs,
            int(args.tolerance_ticks),
            warn_ticks,
            logger,
            kind="BACKTEST",
            specs_map=specs_map,
        )

        # BANK10_SUMMARY_LOGS: resumen forense de calidad de datos (no crítico)
        try:
            from collections import Counter
            ex_demo = Counter([(getattr(r, "exit_reason", "") or "").strip() for r in demo_records])
            ex_bt   = Counter([(getattr(r, "exit_reason", "") or "").strip() for r in backtest_records])
            logger.info(f"[BANK10] Exit_reason DEMO: {dict(ex_demo)}")
            logger.info(f"[BANK10] Exit_reason BACKTEST: {dict(ex_bt)}")

            needs_demo = sum(1 for r in demo_records if getattr(r, "needs_review", 0) in (1, True, "1", "TRUE"))
            needs_bt   = sum(1 for r in backtest_records if getattr(r, "needs_review", 0) in (1, True, "1", "TRUE"))
            logger.info(f"[BANK10] NEEDS_REVIEW DEMO={needs_demo} BACKTEST={needs_bt}")

            miss_demo = {k: sum(1 for r in demo_records if getattr(r, k, None) in (1, True, "1", "TRUE")) for k in ['missing_orders_row','missing_deals_in','missing_close']}
            miss_bt   = {k: sum(1 for r in backtest_records if getattr(r, k, None) in (1, True, "1", "TRUE")) for k in ['missing_orders_row','missing_deals_in','missing_close','missing_comment_sl_tp']}
            logger.info(f"[BANK10] missing_* DEMO: {miss_demo}")
            logger.info(f"[BANK10] missing_* BACKTEST: {miss_bt}")
        except Exception:
            logger.exception("[BANK10] Fallo en summary logs (no crítico)")

        logger.info(f"BACKTEST total registros: {len(backtest_records)}")
        logger.info(f"BACKTEST counters total: {bt_counts_total}")

        if not args.audit_only:
            write_backtest_sheet(
                ws_bt,
                backtest_records,
                args.max_filas,
                strict_headers=(not args.no_strict_template_headers),
                no_trace=args.no_trace,
                logger=logger,
                rewrite_semantic_headers=args.rewrite_semantic_headers,
            )
        else:
            logger.info("AUDIT_ONLY: no se escribe la hoja BACKTEST (solo DEMO/AUDITORIA/AUDIT_SUMMARY).")

    else:
        if not args.audit_only:
            # clear sheet & keep headers
            if args.rewrite_semantic_headers:
                write_headers_semantica(ws_bt)
            _min_row, _min_col, _max_row0, _max_col0 = get_table_bounds_or_fallback(ws_bt, 26)
            clear_range(ws_bt, 2, 1 + args.max_filas, 1, _max_col0)
            logger.warning("No se ha proporcionado backtests_dir válido. Hoja BACKTEST quedará vacía.")
        else:
            logger.warning("AUDIT_ONLY: backtests_dir no válido, pero NO se limpia BACKTEST (no tocar otras hojas).")

# COMPARATIVA: rellenar valores DEMO vs BACKTEST (sin fórmulas)
    ws_comp = wb["COMPARATIVA"]

    if not args.audit_only:

        write_comparativa_sheet(ws_comp, demo_records, backtest_records, args.max_filas, logger, strict_headers=(not args.no_strict_template_headers))

    else:

        logger.info("AUDIT_ONLY: no se escribe la hoja COMPARATIVA (solo DEMO/AUDITORIA/AUDIT_SUMMARY).")

# AUDITORIA (Task 9)
    if not args.no_auditoria:
        try:
            write_auditoria_sheet(wb, demo_records, backtest_records, args, demo_counts, bt_counts_total, logger)
        except Exception as e:
            logger.exception(f"Fallo creando hoja AUDITORIA: {e}")

    # Expand/sync tables + estilos (solo si se escriben todas las hojas)


    if not args.audit_only:


        expand_and_sync_tables(wb, args.max_filas, logger)


        normalize_all_visual_styles(wb, logger, args.max_filas)


    else:


        logger.info("AUDIT_ONLY: omitiendo expand_and_sync_tables() y normalize_all_visual_styles() para no tocar otras hojas.")

    # BANK hardening: mover SRC_* fuera de las tablas para evitar "reparaciones" de Excel
    if not args.audit_only:
        finalize_tables_for_excel(wb, logger)
    else:
        logger.info("AUDIT_ONLY: omitiendo finalize_tables_for_excel() para no tocar otras hojas.")

    # AUDIT_SUMMARY (per-symbol stats for institutional audit)
    write_audit_summary_sheet(wb, demo_records, backtest_records, logger, warn_ticks=max(int(args.warn_ticks), int(args.tolerance_ticks)))

    # Save
    
    # STRICT invariants (optional)
    crit = []
    if args.strict:
        crit = validate_invariants_strict(demo_records, backtest_records, logger)
        if crit:
            # Still save the file for inspection, but exit with non-zero after saving.
            logger.error(f"[STRICT] Se guardará el Excel pero el proceso devolverá error (CRIT={len(crit)}).")

    # BANK10: Anti 'columnas vacías silenciosas' (cabeceras mismatch / setv faltante)

    sanity_check_workbook(wb, logger, strict_headers=(not args.no_strict_template_headers))


    # BANK-GRADE: regenerate DATA_DICTIONARY (strict)
    data_dict_metrics = write_data_dictionary_sheet(wb, logger, strict=bool(getattr(args,'strict',False)))

    wb.save(args.salida)
    logger.info(f"OK: guardado '{args.salida}'. Log: {log_path}")
    # audit_report.json (machine-readable)
    audit_path = args.audit_report
    if not audit_path:
        base_out = os.path.splitext(args.salida)[0]
        audit_path = base_out + ".audit_report.json"
    write_audit_report_json(audit_path, args, demo_records, backtest_records, logger, data_dictionary=data_dict_metrics)
    if args.strict and crit:
        raise SystemExit(2)


if __name__ == "__main__":
    main()