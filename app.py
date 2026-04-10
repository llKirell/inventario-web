from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import ctypes
import asyncio
import json
import re
from typing import Optional

import flet as ft
import openpyxl
import pandas as pd
try:
    import win32com.client as win32  # type: ignore
except Exception:
    win32 = None

MOV_SHEET = "Movimientos"
STOCK_SHEET = "Stock"
DASHBOARD_KEY = "DASHBOARD"
DATA_KEY = "DATOS"
CUENTAS_KEY = "CUENTAS"
RESUMEN_KEY = "RESUMEN"
GESTION_KEY = "GESTION"

ACCOUNTS = ["KCC", "COLOMBINA", "SINERGIAS"]
ACCOUNT_LABELS = {
    "KCC": "Kimberly Clark",
    "COLOMBINA": "Colombina",
    "SINERGIAS": "DIAGEO/KAHAN",
}
MOVEMENT_TYPES = ["Ingreso", "Salida", "Ajuste", "Modificar saldo"]
INSUMO_CATALOG = [
    "Bidones de agua",
    "Strech film",
    "Etiqueta de LPN",
    "Hojas bond",
    "Vasos",
    "Presintos",
]
INSUMOS_BY_ACCOUNT = {acc: INSUMO_CATALOG[:] for acc in ACCOUNTS}
RESPONSABLES = ["Erik Plasencia", "Jhedy Ramos"]
OBS_OPTIONS = ["ABASTE", "PRESTAMO A OTRA CUENTA", "RECEPCION DE MERCADERIA"]
DEFAULT_BASE_DIR = (
    r"\\dinet.local\public\Cuentas Operaciones\Kimberly Clark\2. Huachipa\22. Control Insumos\Suministros\2026"
)
INSUMO_FILE_MAP = {
    "Bidones de agua": "KARDEX B.AGUA 2026.xlsx",
    "Etiqueta de LPN": "KARDEX ETQ LPN 2026.xlsx",
    "Strech film": "KARDEX FILM 2026.xlsx",
    "Hojas bond": "KARDEX HOJAS BOND 2026.xlsx",
    "Presintos": "KARDEX PRECINTOS 2026.xlsx",
    "Vasos": "KARDEX VASOS 2026.xlsx",
}
PREFERRED_INSUMO_ORDER = INSUMO_CATALOG[:]
INSUMO_IMAGE_FILE_MAP = {
    "Bidones de agua": "bidones_agua.png",
    "Etiqueta de LPN": "etiqueta_lpn.png",
    "Strech film": "strech_film.png",
    "Hojas bond": "hojas_bond.png",
    "Presintos": "presintos.png",
    "Vasos": "vasos.png",
}
INSUMO_IMAGE_KEYWORDS = {
    "Bidones de agua": ["bidon", "agua", "botellon"],
    "Etiqueta de LPN": ["etiqueta", "lpn", "label"],
    "Strech film": ["film", "strech", "stretch", "pre estirado"],
    "Hojas bond": ["bond", "hoja", "papel", "a4"],
    "Presintos": ["precinto", "presinto", "seal"],
    "Vasos": ["vaso", "vasos", "cup"],
}
INSUMO_LAYOUTS = {
    "Bidones de agua": {
        "KCC": {"sheet_hint": "BIDONES DE AGUA KCC", "start_row": 11},
        "COLOMBINA": {"sheet_hint": "BIDONES DE AGUA COLOMBINA", "start_row": 11},
        "SINERGIAS": {"sheet_hint": "BIDONES DE AGUA DIAGEO KAHAN", "start_row": 11},
    },
    "Etiqueta de LPN": {
        "KCC": {"sheet_hint": "ETQ LPN KCC", "start_row": 10},
        "COLOMBINA": {"sheet_hint": "ETQ LPN COLOMBINA", "start_row": 10},
        "SINERGIAS": {"sheet_hint": "ETQ LPN SINERGIAS", "start_row": 10},
    },
    "Strech film": {
        "KCC": {"sheet_hint": "PRE ESTIRADO KCC", "start_row": 10},
        "COLOMBINA": {"sheet_hint": "PRE ESTIRADO COLOMBINA", "start_row": 10},
        "SINERGIAS": {"sheet_hint": "PRE ESTIRADO SINERGIAS", "start_row": 10},
    },
    "Hojas bond": {
        "KCC": {"sheet_hint": "HOJAS BOND KCC", "start_row": 10},
        "COLOMBINA": {"sheet_hint": "HOJAS BOND COLOMBINA", "start_row": 10},
        "SINERGIAS": {"sheet_hint": "HOJAS BOND SINERGIA", "start_row": 10},
    },
    "Presintos": {
        "KCC": {"sheet_hint": "PRECINTOS KCC", "start_row": 10},
        "COLOMBINA": {"sheet_hint": "PRECINTOS COLOMBINA", "start_row": 10},
        "SINERGIAS": {"sheet_hint": "PRECINTOS DIAGEO KAHAN", "start_row": 10},
    },
    "Vasos": {
        "KCC": {"sheet_hint": "VASOS KCC", "start_row": 10},
        "COLOMBINA": {"sheet_hint": "VASOS COLOMBINA", "start_row": 10},
        "SINERGIAS": {"sheet_hint": "VASOS SINERGIAS", "start_row": 10},
    },
}
LEGACY_LAYOUT = {
    "KCC": {"sheet_hint": "BIDONES DE AGUA KCC", "start_row": 11},
    "COLOMBINA": {"sheet_hint": "BIDONES DE AGUA COLOMBINA", "start_row": 11},
    "SINERGIAS": {"sheet_hint": "BIDONES DE AGUA DIAGEO KAHAN", "start_row": 11},
}


def _normalize_text_for_match(text: str) -> str:
    cleaned = re.sub(r"[^A-Z0-9]+", " ", str(text).upper())
    cleaned = cleaned.replace("DIAGEO KAHAN", "SINERGIAS").replace("SINERGIA", "SINERGIAS")
    cleaned = re.sub(r"\bKKC\b", "KCC", cleaned)
    return " ".join(cleaned.split())


def _insumo_name_from_kardex_filename(file_name: str) -> str:
    stem = Path(file_name).stem.strip()
    if not stem.upper().startswith("KARDEX"):
        return ""
    raw = re.sub(r"^KARDEX\s+", "", stem, flags=re.IGNORECASE).strip()
    raw = re.sub(r"\b20\d{2}\b", "", raw).strip(" -_")
    norm = _normalize_text_for_match(raw)

    legacy_names = {
        "B AGUA": "Bidones de agua",
        "BAGUA": "Bidones de agua",
        "ETQ LPN": "Etiqueta de LPN",
        "FILM": "Strech film",
        "HOJAS BOND": "Hojas bond",
        "PRECINTOS": "Presintos",
        "VASOS": "Vasos",
    }
    if norm in legacy_names:
        return legacy_names[norm]

    if not raw:
        return ""

    # Conserva acronimos comunes en mayusculas.
    named = raw.title()
    named = re.sub(r"\bLpn\b", "LPN", named)
    named = re.sub(r"\bKcc\b", "KCC", named)
    return named


def discover_kardex_file_map(base_dir: Path) -> dict[str, str]:
    if not base_dir.exists():
        return {}
    discovered: dict[str, str] = {}
    for path in sorted(base_dir.glob("KARDEX *2026.xlsx")):
        insumo = _insumo_name_from_kardex_filename(path.name)
        if not insumo:
            continue
        discovered[insumo] = path.name
    return discovered


def update_catalog_from_base_dir(base_dir: Path) -> int:
    global INSUMO_FILE_MAP, INSUMO_CATALOG, INSUMOS_BY_ACCOUNT

    discovered = discover_kardex_file_map(base_dir)
    if not discovered:
        return len(INSUMO_CATALOG)

    ordered: dict[str, str] = {}
    for ins in PREFERRED_INSUMO_ORDER:
        if ins in discovered:
            ordered[ins] = discovered.pop(ins)
    for ins in sorted(discovered.keys()):
        ordered[ins] = discovered[ins]

    INSUMO_FILE_MAP = ordered
    INSUMO_CATALOG = list(ordered.keys())
    INSUMOS_BY_ACCOUNT = {acc: INSUMO_CATALOG[:] for acc in ACCOUNTS}
    return len(INSUMO_CATALOG)

MOV_COLUMNS = [
    "id_mov",
    "fecha",
    "cuenta",
    "tipo",
    "insumo",
    "cantidad",
    "unidad",
    "lote",
    "documento",
    "responsable",
    "observacion",
    "legacy_sheet",
    "legacy_row",
]


@dataclass
class Movement:
    cuenta: str
    tipo: str
    insumo: str
    cantidad: float
    unidad: str
    lote: str
    documento: str
    responsable: str
    observacion: str
    fecha: datetime


class InventoryStore:
    def __init__(self, excel_path: Path, db_path: Optional[Path] = None):
        self.excel_path = excel_path
        if db_path is None:
            safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", excel_path.stem).strip("_")
            db_name = f"DB_MOVIMIENTOS_{safe_name}.xlsx"
            db_path = Path(__file__).resolve().parent / db_name
        self.db_path = db_path

    def ensure_file(self) -> None:
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        if self.db_path.exists():
            return

        empty_mov = pd.DataFrame(columns=MOV_COLUMNS)
        empty_stock = pd.DataFrame(columns=["cuenta", "insumo", "unidad", "stock_actual"])

        with pd.ExcelWriter(self.db_path, engine="openpyxl") as writer:
            empty_mov.to_excel(writer, sheet_name=MOV_SHEET, index=False)
            empty_stock.to_excel(writer, sheet_name=STOCK_SHEET, index=False)

    def read_movements(self) -> pd.DataFrame:
        self.ensure_file()
        try:
            df = pd.read_excel(self.db_path, sheet_name=MOV_SHEET)
        except ValueError:
            df = pd.DataFrame(columns=MOV_COLUMNS)

        if df.empty:
            return pd.DataFrame(columns=MOV_COLUMNS)

        for col in MOV_COLUMNS:
            if col not in df.columns:
                df[col] = ""

        df = df[MOV_COLUMNS].copy()
        df["cuenta"] = df["cuenta"].astype(str).str.upper().str.strip().replace({"": "KCC"})
        df["id_mov"] = pd.to_numeric(df["id_mov"], errors="coerce")
        if df["id_mov"].isna().all():
            df["id_mov"] = range(1, len(df) + 1)
        df["id_mov"] = df["id_mov"].fillna(0).astype(int)
        df["cantidad"] = pd.to_numeric(df["cantidad"], errors="coerce").fillna(0.0)
        df["fecha"] = pd.to_datetime(df["fecha"], errors="coerce")
        df["legacy_row"] = pd.to_numeric(df["legacy_row"], errors="coerce")
        return df

    def read_stock(self, cuenta: Optional[str] = None, insumo: str = "") -> pd.DataFrame:
        mov = self.read_movements()
        base = (
            self.read_stock_from_movements(mov)
            if not mov.empty
            else pd.DataFrame(columns=["cuenta", "insumo", "unidad", "stock_actual"])
        )

        # Stock visual siempre prioriza el maestro (Disponible/Saldo real por hoja).
        scoped_accounts = [cuenta] if (cuenta and cuenta in ACCOUNTS and cuenta != "TODAS") else None
        legacy_stock = self.read_legacy_current_stock(insumo=insumo, accounts=scoped_accounts)
        if not legacy_stock.empty:
            if base.empty:
                base = legacy_stock.copy()
            else:
                legacy_keys = {
                    (
                        str(r.cuenta).strip().upper(),
                        str(r.insumo).strip().lower(),
                        str(r.unidad).strip().upper(),
                    )
                    for r in legacy_stock.itertuples(index=False)
                }
                mask_legacy = base.apply(
                    lambda x: (
                        str(x["cuenta"]).strip().upper(),
                        str(x["insumo"]).strip().lower(),
                        str(x["unidad"]).strip().upper(),
                    )
                    in legacy_keys,
                    axis=1,
                )
                base = base[~mask_legacy]
                base = pd.concat([base, legacy_stock], ignore_index=True)

        if cuenta and cuenta != "TODAS":
            base = base[base["cuenta"] == cuenta]

        if insumo.strip():
            needle = insumo.strip().lower()
            base = base[base["insumo"].astype(str).str.lower().str.contains(needle, na=False, regex=False)]

        if base.empty:
            return pd.DataFrame(columns=["cuenta", "insumo", "unidad", "stock_actual"])
        return base.sort_values(["cuenta", "insumo", "unidad"])

    def read_legacy_current_stock(self, insumo: str = "", accounts: Optional[list[str]] = None) -> pd.DataFrame:
        try:
            wb = openpyxl.load_workbook(self.excel_path, data_only=True)
            sheet_names = self._visible_sheet_names(wb)
            rows: list[dict] = []
            resolved_insumo = (insumo or self._insumo_from_excel_path()).strip()
            accounts_to_scan = accounts if accounts else ACCOUNTS
            for account in accounts_to_scan:
                sheet_name = self._resolve_sheet_for_account(sheet_names, account, resolved_insumo)
                if not sheet_name:
                    continue
                ws = wb[sheet_name]
                start_row, col_map = self._sheet_legacy_layout_openpyxl(ws, account, resolved_insumo)
                last_saldo, last_saldo_row, has_activity_after_start = self._last_saldo_with_row_openpyxl(
                    ws,
                    start_row,
                    int(col_map["SALDO"]),
                    int(col_map["FECHA"]),
                    int(col_map["IN"]),
                    int(col_map["OUT"]),
                    int(col_map["OBS"]),
                )
                # Si el unico saldo numerico es la fila inicial y hay movimientos despues,
                # el saldo cacheado no es confiable (caso VASOS KCC). En ese caso, recalcula.
                use_saldo = last_saldo is not None and not (
                    last_saldo_row == start_row and has_activity_after_start
                )
                if use_saldo:
                    rows.append(
                        {
                            "cuenta": account,
                            "insumo": resolved_insumo,
                            "unidad": "UND",
                            "stock_actual": float(last_saldo),
                        }
                    )
                    continue
                stock_inicial = self._read_stock_inicial_from_header(ws)
                if stock_inicial is None:
                    stock_inicial = 0.0
                total_in = 0.0
                total_out = 0.0
                for r in range(start_row, ws.max_row + 1):
                    fecha_v = ws.cell(row=r, column=int(col_map["FECHA"])).value
                    in_v = self._to_float(ws.cell(row=r, column=int(col_map["IN"])).value)
                    out_v = self._to_float(ws.cell(row=r, column=int(col_map["OUT"])).value)
                    obs_v = ws.cell(row=r, column=int(col_map["OBS"])).value

                    if (fecha_v is None or str(fecha_v).strip() == "") and in_v is None and out_v is None and (
                        obs_v is None or str(obs_v).strip() == ""
                    ):
                        continue

                    total_in += in_v or 0.0
                    total_out += out_v or 0.0

                stock_val = stock_inicial + total_in - total_out
                rows.append(
                    {
                        "cuenta": account,
                        "insumo": resolved_insumo,
                        "unidad": "UND",
                        "stock_actual": float(stock_val),
                    }
                )
            return pd.DataFrame(rows, columns=["cuenta", "insumo", "unidad", "stock_actual"])
        except Exception:
            return pd.DataFrame(columns=["cuenta", "insumo", "unidad", "stock_actual"])

    @staticmethod
    def _read_available_stock_from_header(ws) -> Optional[float]:
        # Busca la etiqueta "Disponible" en la fila 5 y toma el primer numero a la derecha.
        header_row = 5
        max_col = min(ws.max_column, 20)
        for c in range(1, max_col + 1):
            text = str(ws.cell(row=header_row, column=c).value or "").strip().upper()
            if "DISPONIBLE" in text:
                for k in range(c + 1, min(c + 6, max_col + 1)):
                    num = InventoryStore._to_float(ws.cell(row=header_row, column=k).value)
                    if num is not None:
                        return float(num)
        # Fallbacks por si el valor esta en celda fija.
        # No usar F5 (Stock inicial), porque distorsiona el stock actual.
        for addr in ("H5", "I5"):
            num = InventoryStore._to_float(ws[addr].value)
            if num is not None:
                return float(num)
        return None

    @staticmethod
    def _read_stock_inicial_from_header(ws) -> Optional[float]:
        header_row = 5
        max_col = min(ws.max_column, 20)
        for c in range(1, max_col + 1):
            text = str(ws.cell(row=header_row, column=c).value or "").strip().upper()
            if "STOCK INICIAL" in text:
                for k in range(c + 1, min(c + 6, max_col + 1)):
                    num = InventoryStore._to_float(ws.cell(row=header_row, column=k).value)
                    if num is not None:
                        return float(num)
        for addr in ("E5", "F5", "D5"):
            num = InventoryStore._to_float(ws[addr].value)
            if num is not None:
                return float(num)
        return None

    def save(self, movements: pd.DataFrame, stock: pd.DataFrame) -> None:
        with pd.ExcelWriter(
            self.db_path,
            engine="openpyxl",
            mode="a",
            if_sheet_exists="replace",
        ) as writer:
            movements.to_excel(writer, sheet_name=MOV_SHEET, index=False)
            stock.to_excel(writer, sheet_name=STOCK_SHEET, index=False)

    def import_legacy_history(self, insumo: str = "") -> tuple[bool, str]:
        try:
            wb = openpyxl.load_workbook(self.excel_path, data_only=True)
            sheet_names = self._visible_sheet_names(wb)
            created_rows: list[dict] = []
            skipped_rows = 0
            default_year = self._extract_year_from_path(self.excel_path) or datetime.now().year
            year_start = datetime(default_year, 1, 1)
            now = datetime.now()
            resolved_insumo = (insumo or self._insumo_from_excel_path()).strip()
            matched_sheets = self._resolve_legacy_sheets(sheet_names, resolved_insumo)

            for sheet_name, account in matched_sheets:
                ws = wb[sheet_name]
                start_row, col_map = self._sheet_legacy_layout_openpyxl(ws, account, resolved_insumo)

                for row_idx in range(start_row, ws.max_row + 1):
                    semana_raw = ws.cell(row=row_idx, column=int(col_map["SEMANA"])).value
                    fecha_raw = ws.cell(row=row_idx, column=int(col_map["FECHA"])).value
                    in_raw = ws.cell(row=row_idx, column=int(col_map["IN"])).value
                    out_raw = ws.cell(row=row_idx, column=int(col_map["OUT"])).value
                    saldo_raw = ws.cell(row=row_idx, column=int(col_map["SALDO"])).value
                    obs_raw = ws.cell(row=row_idx, column=int(col_map["OBS"])).value

                    if all(
                        (v is None or str(v).strip() == "")
                        for v in (semana_raw, fecha_raw, in_raw, out_raw, saldo_raw, obs_raw)
                    ):
                        continue

                    fecha = self._parse_legacy_date(fecha_raw, default_year)
                    if pd.isna(fecha):
                        skipped_rows += 1
                        continue

                    fecha_dt = fecha.to_pydatetime()
                    if fecha_dt < year_start or fecha_dt > now:
                        skipped_rows += 1
                        continue

                    in_val = self._to_float(in_raw)
                    out_val = self._to_float(out_raw)
                    saldo_val = self._to_float(saldo_raw)
                    obs = str(obs_raw or "").strip()
                    semana = str(semana_raw or "").strip()
                    obs_upper = obs.upper()

                    # Fila de apertura (ejemplo: OBS=SALDO, IN/OUT vacios, SALDO con valor)
                    if (not in_val or in_val <= 0) and (not out_val or out_val <= 0):
                        if saldo_val is not None and saldo_val > 0 and "SALDO" in obs_upper:
                            created_rows.append(
                                {
                                    "id_mov": 0,
                                    "fecha": fecha_dt,
                                    "cuenta": account,
                                    "tipo": "Ingreso",
                                    "insumo": resolved_insumo,
                                    "cantidad": float(saldo_val),
                                    "unidad": "UND",
                                    "lote": "",
                                    "documento": "HISTORICO",
                                    "responsable": account,
                                    "observacion": "SALDO INICIAL",
                                    "legacy_sheet": sheet_name,
                                    "legacy_row": row_idx,
                                }
                            )
                            continue
                        skipped_rows += 1
                        continue

                    if in_val is not None and in_val > 0:
                        created_rows.append(
                            {
                                "id_mov": 0,
                                "fecha": fecha_dt,
                                "cuenta": account,
                                "tipo": "Ingreso",
                                "insumo": resolved_insumo,
                                "cantidad": float(in_val),
                                "unidad": "UND",
                                "lote": "",
                                "documento": "HISTORICO",
                                "responsable": account,
                                "observacion": obs or semana or "INGRESO",
                                "legacy_sheet": sheet_name,
                                "legacy_row": row_idx,
                            }
                        )

                    if out_val is not None and out_val > 0:
                        created_rows.append(
                            {
                                "id_mov": 0,
                                "fecha": fecha_dt,
                                "cuenta": account,
                                "tipo": "Salida",
                                "insumo": resolved_insumo,
                                "cantidad": float(out_val),
                                "unidad": "UND",
                                "lote": "",
                                "documento": "HISTORICO",
                                "responsable": account,
                                "observacion": obs or semana or "SALIDA",
                                "legacy_sheet": sheet_name,
                                "legacy_row": row_idx,
                            }
                        )

            if not created_rows:
                available = ", ".join(sheet_names)
                return (
                    False,
                    "No se encontraron movimientos historicos validos para importar. "
                    f"Hojas detectadas: {available}",
                )

            mov = pd.DataFrame(created_rows, columns=MOV_COLUMNS).sort_values("fecha")
            mov["id_mov"] = range(1, len(mov) + 1)
            stock = self.read_stock_from_movements(mov)
            self.save(mov, stock)
            used = ", ".join([f"{sheet}=>{account}" for sheet, account in matched_sheets]) or "ninguna"
            return (
                True,
                f"Historico importado: {len(mov)} movimientos. Filas omitidas: {skipped_rows}. "
                f"Hojas usadas: {used}",
            )
        except PermissionError:
            return (
                False,
                "Sin permisos para importar en este Excel. Cierra el archivo y valida acceso de escritura en la ruta.",
            )
        except Exception as exc:
            return False, f"Error al importar historico: {exc}"

    def register(self, movement: Movement) -> tuple[bool, str]:
        legacy_sheet = ""
        legacy_row = ""
        master_written = False
        try:
            mov = self.read_movements()
            stock = self.read_stock(cuenta=movement.cuenta)

            if movement.cuenta not in ACCOUNTS:
                return False, "Cuenta invalida."
            if movement.tipo not in MOVEMENT_TYPES:
                return False, "Tipo invalido."

            mask = (stock["insumo"] == movement.insumo) & (stock["unidad"] == movement.unidad)
            actual = float(stock.loc[mask, "stock_actual"].sum()) if not stock.empty else 0.0

            signed_qty = 0.0
            if movement.tipo == "Ingreso":
                if movement.cantidad <= 0:
                    return False, "La cantidad debe ser mayor a 0."
                signed_qty = movement.cantidad
            elif movement.tipo == "Salida":
                if movement.cantidad <= 0:
                    return False, "La cantidad debe ser mayor a 0."
                if movement.cantidad > actual:
                    return False, f"Stock insuficiente en {movement.cuenta}. Disponible: {actual:.2f} {movement.unidad}"
                signed_qty = -movement.cantidad
            elif movement.tipo == "Ajuste":
                if movement.cantidad == 0:
                    return False, "En ajuste la cantidad no puede ser 0."
                signed_qty = movement.cantidad
                if actual + signed_qty < 0:
                    return False, f"Ajuste invalido. Stock quedaria negativo en {movement.cuenta}."
            else:
                # Modificar saldo: cantidad = nuevo saldo deseado
                target = movement.cantidad
                if target < 0:
                    return False, "El saldo objetivo no puede ser negativo."
                signed_qty = target - actual

            # Flujo unificado por openpyxl: en este entorno COM no abre de forma confiable en red.
            sheet_row = self.append_to_legacy_sheet(movement, signed_qty)
            if sheet_row:
                legacy_sheet, legacy_row_num = sheet_row
                legacy_row = str(legacy_row_num)
                master_written = True
            else:
                return False, (
                    "No se pudo registrar en Excel maestro; el movimiento no se guardo en la base. "
                    "Verifica permisos/bloqueo del archivo y reintenta."
                )

            max_id = int(mov["id_mov"].max()) if not mov.empty else 0
            next_id = max_id + 1

            new_row = pd.DataFrame(
                [
                    {
                        "id_mov": next_id,
                        "fecha": movement.fecha,
                        "cuenta": movement.cuenta,
                        "tipo": movement.tipo,
                        "insumo": movement.insumo,
                        "cantidad": signed_qty,
                        "unidad": movement.unidad,
                        "lote": movement.lote,
                        "documento": movement.documento,
                        "responsable": movement.responsable,
                        "observacion": movement.observacion,
                        "legacy_sheet": legacy_sheet,
                        "legacy_row": legacy_row,
                    }
                ]
            )

            mov = pd.concat([mov, new_row], ignore_index=True)
            mov = mov.sort_values("fecha", na_position="last")
            stock_total = self.read_stock_from_movements(mov)
            self.save(mov, stock_total)
            # Verificacion defensiva: confirma que el movimiento quedo persistido en la DB.
            verify_mov = self.read_movements()
            if verify_mov.empty or int(next_id) not in set(pd.to_numeric(verify_mov["id_mov"], errors="coerce").fillna(0).astype(int)):
                return False, "Movimiento no persistido en DB. Reintenta con el Excel maestro cerrado."
            return True, f"Movimiento registrado en cuenta {movement.cuenta} (ID {next_id})."
        except PermissionError:
            if master_written and legacy_sheet and str(legacy_row).strip().isdigit():
                self._rollback_master_insert(legacy_sheet, int(float(legacy_row)))
            return (
                False,
                "Sin permisos para escribir en el Excel. Cierra el archivo si esta abierto y valida permisos en la ruta de red.",
            )
        except Exception as exc:
            if master_written and legacy_sheet and str(legacy_row).strip().isdigit():
                self._rollback_master_insert(legacy_sheet, int(float(legacy_row)))
            return False, f"Error al guardar en Excel: {exc}"

    def delete_movement(self, movement_id: int) -> tuple[bool, str]:
        try:
            mov = self.read_movements()
            if mov.empty:
                return False, "No hay movimientos para eliminar."

            target = mov[mov["id_mov"] == int(movement_id)]
            if target.empty:
                return False, f"No existe movimiento con ID {movement_id}."
            row = target.iloc[0]

            legacy_sheet = str(row.get("legacy_sheet", "") or "").strip()
            legacy_row = self._to_float(row.get("legacy_row"))
            deleted_master_row: Optional[int] = None
            wb = openpyxl.load_workbook(self.excel_path)
            sheet_names = self._visible_sheet_names(wb)
            if legacy_sheet and legacy_row and legacy_sheet in sheet_names:
                ws = wb[legacy_sheet]
                ws.delete_rows(int(legacy_row), 1)
                deleted_master_row = int(legacy_row)
            else:
                deleted_master_row = self._delete_master_row_by_match(wb, row)

            if deleted_master_row is None:
                return False, (
                    f"No se pudo eliminar en Excel maestro para ID {movement_id}. "
                    "No se elimino en la base para mantener consistencia."
                )

            wb.save(self.excel_path)

            sheet_for_adjust = legacy_sheet or str(row.get("legacy_sheet", "") or "")
            if sheet_for_adjust:
                same_sheet = mov["legacy_sheet"].astype(str) == sheet_for_adjust
                legacy_rows = pd.to_numeric(mov["legacy_row"], errors="coerce")
                mov.loc[same_sheet & (legacy_rows > int(deleted_master_row)), "legacy_row"] = (
                    legacy_rows[same_sheet & (legacy_rows > int(deleted_master_row))] - 1
                )

            mov = mov[mov["id_mov"] != int(movement_id)].copy()
            stock_total = self.read_stock_from_movements(mov)
            self.save(mov, stock_total)
            return True, f"Movimiento {movement_id} eliminado."
        except PermissionError:
            return False, "Sin permisos para eliminar en el Excel maestro o base."
        except Exception as exc:
            return False, f"Error al eliminar movimiento: {exc}"

    def _delete_master_row_by_match(self, wb, mov_row: pd.Series) -> Optional[int]:
        cuenta = str(mov_row.get("cuenta", "")).strip().upper()
        insumo = str(mov_row.get("insumo", "") or self._insumo_from_excel_path()).strip()
        sheet_name = self._resolve_sheet_for_account(self._visible_sheet_names(wb), cuenta, insumo)
        if not sheet_name:
            return None
        ws = wb[sheet_name]
        start_row, col_map = self._sheet_legacy_layout_openpyxl(ws, cuenta, insumo)
        fecha_col = int(col_map["FECHA"])
        in_col = int(col_map["IN"])
        out_col = int(col_map["OUT"])
        obs_col = int(col_map["OBS"])

        fecha = pd.to_datetime(mov_row.get("fecha"), errors="coerce")
        qty = float(pd.to_numeric(mov_row.get("cantidad"), errors="coerce") or 0.0)
        in_qty = qty if qty > 0 else 0.0
        out_qty = abs(qty) if qty < 0 else 0.0
        obs = str(mov_row.get("observacion", "") or "").strip().upper()

        best_row: Optional[int] = None
        for r in range(start_row, ws.max_row + 1):
            d = ws.cell(row=r, column=fecha_col).value
            e = self._to_float(ws.cell(row=r, column=in_col).value) or 0.0
            f = self._to_float(ws.cell(row=r, column=out_col).value) or 0.0
            h = str(ws.cell(row=r, column=obs_col).value or "").strip().upper()

            if (e == 0.0 and f == 0.0) or d is None:
                continue

            d_ts = pd.to_datetime(d, errors="coerce")
            same_day = pd.notna(fecha) and pd.notna(d_ts) and fecha.date() == d_ts.date()
            same_io = abs(e - in_qty) < 1e-9 and abs(f - out_qty) < 1e-9
            same_obs = True

            if same_day and same_io and same_obs:
                best_row = r
                break

        if best_row is None:
            return None
        ws.delete_rows(best_row, 1)
        return best_row

    def _rollback_master_insert(self, sheet_name: str, row_idx: int) -> None:
        try:
            wb = openpyxl.load_workbook(self.excel_path)
            if sheet_name not in wb.sheetnames:
                return
            ws = wb[sheet_name]
            ws.delete_rows(int(row_idx), 1)
            wb.save(self.excel_path)
        except Exception:
            # Mejor esfuerzo: no interrumpe el flujo de error principal.
            pass

    def append_to_legacy_sheet(self, movement: Movement, signed_qty: float) -> Optional[tuple[str, int]]:
        if self._is_file_locked_windows(self.excel_path):
            raise PermissionError(
                f"El archivo maestro esta en uso: {self.excel_path}. Cierra el Excel en todas las sesiones y reintenta."
            )
        wb = openpyxl.load_workbook(self.excel_path)
        sheet_name = self._resolve_sheet_for_account(self._visible_sheet_names(wb), movement.cuenta, movement.insumo)
        if not sheet_name:
            raise ValueError(f"No se pudo resolver layout de {movement.insumo}-{movement.cuenta}.")

        ws = wb[sheet_name]
        start_row, col_map = self._sheet_legacy_layout_openpyxl(ws, movement.cuenta, movement.insumo)
        ok_layout, missing = self._validate_layout_cols(col_map, ["FECHA", "IN", "OUT", "OBS", "SALDO"])
        if not ok_layout:
            raise ValueError(f"No se pudo resolver layout de {movement.insumo}-{movement.cuenta}. Faltan: {', '.join(missing)}")
        fecha_col = int(col_map["FECHA"])
        in_col = int(col_map["IN"])
        out_col = int(col_map["OUT"])
        obs_col = int(col_map["OBS"])
        target_row = self._next_data_row_openpyxl(ws, start_row, fecha_col, in_col, out_col, obs_col)

        in_qty = signed_qty if signed_qty > 0 else None
        out_qty = abs(signed_qty) if signed_qty < 0 else None

        ws.cell(row=target_row, column=fecha_col).value = movement.fecha
        ws.cell(row=target_row, column=fecha_col).number_format = "d/mm/yyyy"
        ws.cell(row=target_row, column=in_col).value = in_qty
        ws.cell(row=target_row, column=out_col).value = out_qty
        ws.cell(row=target_row, column=obs_col).value = (movement.observacion or "").strip().upper()

        wb.save(self.excel_path)
        return sheet_name, target_row

    def append_to_legacy_sheet_com(self, movement: Movement, signed_qty: float) -> Optional[tuple[str, int]]:
        if win32 is None:
            return None
        if self._is_file_locked_windows(self.excel_path):
            raise PermissionError(
                f"El archivo maestro esta en uso: {self.excel_path}. Cierra el Excel en todas las sesiones y reintenta."
            )
        excel = None
        wb = None
        try:
            excel = win32.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.Interactive = False
            excel.AskToUpdateLinks = False
            try:
                wb = excel.Workbooks.Open(
                    str(self.excel_path),
                    UpdateLinks=0,
                    ReadOnly=False,
                    IgnoreReadOnlyRecommended=True,
                    Notify=False,
                    AddToMru=False,
                    Local=True,
                )
            except Exception as exc:
                raise PermissionError(
                    f"El archivo maestro esta en uso o bloqueado: {self.excel_path}. "
                    "Cierra cualquier sesion de Excel y reintenta."
                ) from exc

            visible_names = [ws.Name for ws in wb.Worksheets if int(ws.Visible) == -1]
            sheet_name = self._resolve_sheet_for_account(visible_names, movement.cuenta, movement.insumo)
            if not sheet_name:
                raise ValueError(f"No se pudo resolver layout de {movement.insumo}-{movement.cuenta}.")
            ws = wb.Worksheets(sheet_name)
            start_row, col_map = self._sheet_layout_from_file(sheet_name, movement.cuenta, movement.insumo)
            ok_layout, missing = self._validate_layout_cols(col_map, ["FECHA", "IN", "OUT", "OBS", "SALDO"])
            if not ok_layout:
                raise ValueError(
                    f"No se pudo resolver layout de {movement.insumo}-{movement.cuenta}. Faltan: {', '.join(missing)}"
                )
            fecha_col = int(col_map["FECHA"])
            in_col = int(col_map["IN"])
            out_col = int(col_map["OUT"])
            obs_col = int(col_map["OBS"])

            row_idx = start_row
            while True:
                val = ws.Cells(row_idx, fecha_col).Value
                if val is None or str(val).strip() == "":
                    break
                row_idx += 1

            in_qty = signed_qty if signed_qty > 0 else None
            out_qty = abs(signed_qty) if signed_qty < 0 else None
            ws.Cells(row_idx, fecha_col).Value = movement.fecha
            ws.Cells(row_idx, in_col).Value = in_qty
            ws.Cells(row_idx, out_col).Value = out_qty
            ws.Cells(row_idx, obs_col).Value = str((movement.observacion or "").strip().upper())

            wb.Save()
            return sheet_name, int(row_idx)
        except ValueError:
            raise
        except PermissionError:
            raise
        except Exception:
            return None
        finally:
            try:
                if wb is not None:
                    wb.Close(SaveChanges=False)
            except Exception:
                pass
            try:
                if excel is not None:
                    excel.Quit()
            except Exception:
                pass

    def _delete_master_row_by_match_com(self, mov_row: pd.Series) -> Optional[int]:
        if win32 is None:
            return None
        if self._is_file_locked_windows(self.excel_path):
            raise PermissionError(
                f"El archivo maestro esta en uso: {self.excel_path}. Cierra el Excel en todas las sesiones y reintenta."
            )
        excel = None
        wb = None
        try:
            excel = win32.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.Interactive = False
            excel.AskToUpdateLinks = False
            try:
                wb = excel.Workbooks.Open(
                    str(self.excel_path),
                    UpdateLinks=0,
                    ReadOnly=False,
                    IgnoreReadOnlyRecommended=True,
                    Notify=False,
                    AddToMru=False,
                    Local=True,
                )
            except Exception as exc:
                raise PermissionError(
                    f"El archivo maestro esta en uso o bloqueado: {self.excel_path}. "
                    "Cierra cualquier sesion de Excel y reintenta."
                ) from exc

            cuenta = str(mov_row.get("cuenta", "")).strip().upper()
            insumo = str(mov_row.get("insumo", "") or self._insumo_from_excel_path()).strip()
            visible_names = [ws.Name for ws in wb.Worksheets if int(ws.Visible) == -1]
            sheet_name = self._resolve_sheet_for_account(visible_names, cuenta, insumo)
            if not sheet_name:
                return None
            ws = wb.Worksheets(sheet_name)
            start_row, col_map = self._sheet_layout_from_file(sheet_name, cuenta, insumo)
            fecha_col = int(col_map["FECHA"])
            in_col = int(col_map["IN"])
            out_col = int(col_map["OUT"])

            fecha = pd.to_datetime(mov_row.get("fecha"), errors="coerce")
            qty = float(pd.to_numeric(mov_row.get("cantidad"), errors="coerce") or 0.0)
            in_qty = qty if qty > 0 else 0.0
            out_qty = abs(qty) if qty < 0 else 0.0

            last_row = int(ws.UsedRange.Rows.Count) + int(ws.UsedRange.Row) - 1
            for r in range(start_row, max(start_row, last_row) + 1):
                d = ws.Cells(r, fecha_col).Value
                e = self._to_float(ws.Cells(r, in_col).Value) or 0.0
                f = self._to_float(ws.Cells(r, out_col).Value) or 0.0
                if d is None:
                    continue
                d_ts = pd.to_datetime(d, errors="coerce")
                same_day = pd.notna(fecha) and pd.notna(d_ts) and fecha.date() == d_ts.date()
                same_io = abs(e - in_qty) < 1e-9 and abs(f - out_qty) < 1e-9
                if same_day and same_io:
                    ws.Rows(r).Delete()
                    wb.Save()
                    return int(r)
            return None
        except PermissionError:
            raise
        except Exception:
            return None
        finally:
            try:
                if wb is not None:
                    wb.Close(SaveChanges=False)
            except Exception:
                pass
            try:
                if excel is not None:
                    excel.Quit()
            except Exception:
                pass

    @staticmethod
    def read_stock_from_movements(mov: pd.DataFrame) -> pd.DataFrame:
        if mov.empty:
            return pd.DataFrame(columns=["cuenta", "insumo", "unidad", "stock_actual"])

        signed_qty = mov.apply(InventoryStore._signed_quantity_row, axis=1)
        stock = (
            mov.assign(signed_qty=signed_qty)
            .groupby(["cuenta", "insumo", "unidad"], as_index=False)["signed_qty"]
            .sum()
            .rename(columns={"signed_qty": "stock_actual"})
            .sort_values(["cuenta", "insumo", "unidad"])
        )
        return stock

    @staticmethod
    def _signed_quantity_row(row: pd.Series) -> float:
        tipo = str(row.get("tipo", "")).strip().lower()
        qty = float(pd.to_numeric(row.get("cantidad", 0), errors="coerce") or 0.0)
        if tipo == "ingreso":
            return abs(qty)
        if tipo == "salida":
            return -abs(qty)
        # Ajustes y eliminar/modificar saldo se guardan como delta firmado
        return qty

    @staticmethod
    def _find_legacy_header_row(raw: pd.DataFrame) -> Optional[int]:
        for idx in range(min(len(raw), 40)):
            row = raw.iloc[idx].fillna("").astype(str).str.upper().tolist()
            if "FECHA" in row and "IN" in row and "OUT" in row:
                return idx
        return None

    @staticmethod
    def _find_col(cols: list[str], key: str) -> Optional[str]:
        for col in cols:
            if col == key:
                return col
        return None

    @staticmethod
    def _to_float(value) -> Optional[float]:
        if value is None:
            return None
        txt = str(value).strip()
        if txt == "" or txt.lower() == "nan":
            return None
        txt = txt.replace(",", ".")
        try:
            return float(txt)
        except Exception:
            num = pd.to_numeric(value, errors="coerce")
            if pd.isna(num):
                return None
            return float(num)

    @staticmethod
    def _extract_year_from_path(path: Path) -> Optional[int]:
        m = re.search(r"(20\\d{2})", str(path))
        if not m:
            return None
        return int(m.group(1))

    @staticmethod
    def _parse_legacy_date(value, default_year: int) -> pd.Timestamp:
        if pd.isna(value):
            return pd.NaT
        if isinstance(value, (datetime, pd.Timestamp)):
            dt = pd.Timestamp(value).to_pydatetime()
            if dt.year != default_year:
                return pd.Timestamp(datetime(default_year, dt.month, dt.day))
            return pd.Timestamp(dt)

        text = str(value).strip()
        if not text:
            return pd.NaT

        dt = pd.to_datetime(text, errors="coerce", dayfirst=True)
        if pd.notna(dt):
            d = dt.to_pydatetime()
            if d.year == 1900 or d.year != default_year:
                return pd.Timestamp(datetime(default_year, d.month, d.day))
            return pd.Timestamp(d)

        months = {
            "ENE": 1,
            "FEB": 2,
            "MAR": 3,
            "ABR": 4,
            "MAY": 5,
            "JUN": 6,
            "JUL": 7,
            "AGO": 8,
            "SET": 9,
            "SEP": 9,
            "OCT": 10,
            "NOV": 11,
            "DIC": 12,
        }
        m = re.search(r"(\\d{1,2})\\s*DE\\s*([A-Z]{3})", text.upper())
        if not m:
            return pd.NaT
        day = int(m.group(1))
        mon_txt = m.group(2)
        month = months.get(mon_txt)
        if not month:
            return pd.NaT
        try:
            return pd.Timestamp(datetime(default_year, month, day))
        except Exception:
            return pd.NaT

    @staticmethod
    def _normalize_name(text: str) -> str:
        cleaned = re.sub(r"[^A-Z0-9]+", " ", str(text).upper())
        cleaned = cleaned.replace("DIAGEO KAHAN", "SINERGIAS").replace("SINERGIA", "SINERGIAS")
        cleaned = re.sub(r"\bKKC\b", "KCC", cleaned)
        return " ".join(cleaned.split())

    @staticmethod
    def _resolve_legacy_sheets(sheet_names: list[str], insumo: str = "") -> list[tuple[str, str]]:
        matched: list[tuple[str, str]] = []
        for account in ACCOUNTS:
            sheet = InventoryStore._resolve_sheet_for_account(sheet_names, account, insumo)
            if sheet:
                matched.append((sheet, account))
        return matched

    @staticmethod
    def _layout_config_for_insumo_account(account: str, insumo: str = "") -> Optional[dict]:
        acc = str(account or "").strip().upper()
        ins = str(insumo or "").strip()
        if ins in INSUMO_LAYOUTS and acc in INSUMO_LAYOUTS[ins]:
            cfg = INSUMO_LAYOUTS[ins][acc]
            return {"sheet_hint": cfg.get("sheet_hint", ""), "start_row": int(cfg.get("start_row", 11))}
        config = LEGACY_LAYOUT.get(acc)
        if not config:
            return None
        return {"sheet_hint": str(config.get("sheet_hint", "")), "start_row": int(config.get("start_row", 11))}

    @staticmethod
    def _resolve_sheet_for_account(sheet_names: list[str], account: str, insumo: str = "") -> Optional[str]:
        config = InventoryStore._layout_config_for_insumo_account(account, insumo)
        if not config:
            return None
        return InventoryStore._resolve_sheet_by_hint(sheet_names, str(config["sheet_hint"]))

    @staticmethod
    def _resolve_sheet_by_hint(sheet_names: list[str], hint: str) -> Optional[str]:
        hint_norm = InventoryStore._normalize_name(hint)
        for original in sheet_names:
            norm = InventoryStore._normalize_name(original)
            if "ANTIGUO" in norm:
                continue
            if hint_norm in norm:
                return original
        return None

    @staticmethod
    def _visible_sheet_names(wb) -> list[str]:
        return [ws.title for ws in wb.worksheets if str(getattr(ws, "sheet_state", "visible")).lower() == "visible"]

    @staticmethod
    def _find_legacy_header_row_openpyxl(ws) -> Optional[int]:
        max_scan = min(ws.max_row, 40)
        for r in range(1, max_scan + 1):
            values = [str(ws.cell(row=r, column=c).value or "").strip().upper() for c in range(1, ws.max_column + 1)]
            if "FECHA" in values and "IN" in values and "OUT" in values and "SALDO" in values and "OBS" in values:
                return r
        return None

    @staticmethod
    def _legacy_col_map_openpyxl(ws, header_row: int) -> dict[str, int]:
        wanted = {"SEMANA", "FECHA", "IN", "OUT", "SALDO", "OBS"}
        mapping: dict[str, int] = {}
        for c in range(1, ws.max_column + 1):
            name = str(ws.cell(row=header_row, column=c).value or "").strip().upper()
            if name == "DIA":
                name = "SEMANA"
            if name in wanted and name not in mapping:
                mapping[name] = c
        return mapping

    @staticmethod
    def _next_data_row_openpyxl(
        ws,
        data_start_row: int,
        fecha_col: int,
        in_col: int,
        out_col: int,
        obs_col: Optional[int] = None,
    ) -> int:
        # Usa la ultima fila con datos (no la primera vacia), porque varios kardex
        # tienen huecos intermedios y formulas extendidas.
        last_used = data_start_row - 1
        for r in range(data_start_row, ws.max_row + 1):
            in_v = ws.cell(row=r, column=in_col).value
            out_v = ws.cell(row=r, column=out_col).value
            obs_v = ws.cell(row=r, column=int(obs_col)).value if obs_col else None
            # FECHA sola puede venir pre-rellenada por formula; movimiento real se define por IN/OUT/OBS.
            has_activity = (in_v not in (None, "")) or (out_v not in (None, "")) or (
                obs_v is not None and str(obs_v).strip() != ""
            )
            if has_activity:
                last_used = r
        return max(data_start_row, last_used + 1)

    @staticmethod
    def _last_saldo_openpyxl(
        ws,
        data_start_row: int,
        saldo_col: int,
        fecha_col: Optional[int] = None,
        in_col: Optional[int] = None,
        out_col: Optional[int] = None,
        obs_col: Optional[int] = None,
    ) -> Optional[float]:
        last, _row, _activity_after_start = InventoryStore._last_saldo_with_row_openpyxl(
            ws, data_start_row, saldo_col, fecha_col, in_col, out_col, obs_col
        )
        return last

    @staticmethod
    def _last_saldo_with_row_openpyxl(
        ws,
        data_start_row: int,
        saldo_col: int,
        fecha_col: Optional[int] = None,
        in_col: Optional[int] = None,
        out_col: Optional[int] = None,
        obs_col: Optional[int] = None,
    ) -> tuple[Optional[float], Optional[int], bool]:
        last: Optional[float] = None
        last_row: Optional[int] = None
        activity_after_start = False
        for r in range(data_start_row, ws.max_row + 1):
            if fecha_col and in_col and out_col and obs_col:
                fecha_v = ws.cell(row=r, column=int(fecha_col)).value
                in_v = ws.cell(row=r, column=int(in_col)).value
                out_v = ws.cell(row=r, column=int(out_col)).value
                obs_v = ws.cell(row=r, column=int(obs_col)).value
                # FECHA sola no define actividad porque algunas plantillas la arrastran por formula.
                has_activity = (in_v not in (None, "")) or (out_v not in (None, "")) or (
                    obs_v is not None and str(obs_v).strip() != ""
                )
                if not has_activity:
                    continue
                if r > data_start_row:
                    activity_after_start = True
            val = ws.cell(row=r, column=saldo_col).value
            num = InventoryStore._to_float(val)
            if num is not None:
                last = float(num)
                last_row = r
        return last, last_row, activity_after_start

    @staticmethod
    def _weekday_es(dt: datetime) -> str:
        names = ["lunes", "martes", "miercoles", "jueves", "viernes", "sabado", "domingo"]
        return names[dt.weekday()]

    def _sheet_layout_from_file(self, sheet_name: str, account: str, insumo: str = "") -> tuple[int, dict[str, int]]:
        try:
            wb = openpyxl.load_workbook(self.excel_path, data_only=False, read_only=True)
            if sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                return self._sheet_legacy_layout_openpyxl(ws, account, insumo)
        except Exception:
            pass
        defaults = {"SEMANA": 3, "FECHA": 4, "IN": 5, "OUT": 6, "SALDO": 7, "OBS": 8}
        cfg = self._layout_config_for_insumo_account(account, insumo) or {"start_row": 11}
        start_row = int(cfg.get("start_row", 11))
        return start_row, defaults

    def _sheet_legacy_layout_openpyxl(self, ws, account: str, insumo: str = "") -> tuple[int, dict[str, int]]:
        cfg = self._layout_config_for_insumo_account(account, insumo) or {"start_row": 11}
        fallback_start = int(cfg.get("start_row", 11))
        header_row = self._find_legacy_header_row_openpyxl(ws)
        col_map: dict[str, int] = {}
        if header_row is not None:
            col_map = self._legacy_col_map_openpyxl(ws, header_row)
        defaults = {"SEMANA": 3, "FECHA": 4, "IN": 5, "OUT": 6, "SALDO": 7, "OBS": 8}
        for k, v in defaults.items():
            col_map.setdefault(k, v)
        start_row = fallback_start
        if header_row is not None:
            start_row = max(fallback_start, int(header_row) + 1)
        return start_row, col_map

    @staticmethod
    def _validate_layout_cols(col_map: dict[str, int], required_cols: list[str]) -> tuple[bool, list[str]]:
        missing: list[str] = []
        for k in required_cols:
            v = col_map.get(k)
            if v is None:
                missing.append(k)
                continue
            try:
                if int(v) <= 0:
                    missing.append(k)
            except Exception:
                missing.append(k)
        return len(missing) == 0, missing

    def _insumo_from_excel_path(self) -> str:
        name = self._normalize_name(self.excel_path.stem)
        for insumo, file_name in INSUMO_FILE_MAP.items():
            if self._normalize_name(Path(file_name).stem) in name:
                return insumo
        generic = _insumo_name_from_kardex_filename(self.excel_path.name)
        return generic or "Bidones de agua"

    @staticmethod
    def _is_file_locked_windows(path: Path) -> bool:
        """Verifica bloqueo de archivo en Windows intentando abrir sin compartir."""
        if not path.exists():
            return False
        if str(path).startswith("\\\\") is False and path.is_dir():
            return False
        GENERIC_READ = 0x80000000
        GENERIC_WRITE = 0x40000000
        OPEN_EXISTING = 3
        INVALID_HANDLE_VALUE = ctypes.c_void_p(-1).value
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        handle = kernel32.CreateFileW(
            str(path),
            GENERIC_READ | GENERIC_WRITE,
            0,  # No sharing: detecta si otro proceso lo tiene tomado.
            None,
            OPEN_EXISTING,
            0,
            None,
        )
        if handle == INVALID_HANDLE_VALUE:
            err = ctypes.get_last_error()
            # 32/33: bloqueo real por otro proceso (sharing violation / lock violation).
            if err in (32, 33):
                return True
            # Otros errores (ej. acceso denegado por ACL) no se tratan como "archivo en uso".
            # Se manejaran luego en la operacion real de escritura con un mensaje especifico.
            return False
        kernel32.CloseHandle(handle)
        return False


def money_like(value: float) -> str:
    return f"{value:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")


def int_like(value: float) -> str:
    return str(int(round(float(value))))


def main(page: ft.Page) -> None:
    # Evita ruido en consola por cierre abrupto de sesion Flet (WinError 10054),
    # manteniendo visibles los demas errores reales.
    try:
        loop = asyncio.get_running_loop()
        prev_handler = loop.get_exception_handler()

        def _loop_exception_handler(loop_obj, context):
            exc = context.get("exception")
            if isinstance(exc, ConnectionResetError) and getattr(exc, "winerror", None) == 10054:
                return
            if prev_handler is not None:
                prev_handler(loop_obj, context)
            else:
                loop_obj.default_exception_handler(context)

        loop.set_exception_handler(_loop_exception_handler)
    except Exception:
        pass

    page.title = "Inventario de Insumos - Flet"
    page.theme_mode = ft.ThemeMode.LIGHT
    page.bgcolor = ft.Colors.BLUE_GREY_50
    page.window_width = 1100
    page.window_height = 760
    page.window.maximized = False
    page.padding = 0

    default_path = DEFAULT_BASE_DIR
    try:
        update_catalog_from_base_dir(Path(default_path))
    except Exception:
        pass
    ui_state_file = Path(__file__).resolve().parent / ".inventory_ui_state.json"
    stock_cache_file = Path(__file__).resolve().parent / ".inventory_stock_cache.json"
    store: Optional[InventoryStore] = None
    selected_movement_id: Optional[int] = None
    active_account: Optional[str] = CUENTAS_KEY
    active_insumo: Optional[str] = None
    validated_insumos: set[str] = set()
    summary_account: str = "KCC"

    excel_path = ft.TextField(label="Ruta carpeta base de Kardex", value=default_path, expand=True)
    status = ft.Text("", selectable=True)
    insumo_options = INSUMO_CATALOG[:]
    unidad_options = ["UND", "CJ", "PQ", "KG", "LT"]

    filter_account_dd = ft.Dropdown(
        label="Cuenta a visualizar",
        options=[ft.dropdown.Option("TODAS")] + [ft.dropdown.Option(acc) for acc in ACCOUNTS],
        value="TODAS",
        width=220,
    )
    account_dd = ft.Dropdown(
        label="Cuenta del movimiento",
        options=[ft.dropdown.Option(acc) for acc in ACCOUNTS],
        value=active_account,
        width=220,
        disabled=True,
    )
    stock_item_filter = ft.TextField(label="Filtrar insumo en stock", width=280)

    mov_table = ft.DataTable(
        columns=[
            ft.DataColumn(ft.Text("ID")),
            ft.DataColumn(ft.Text("Fecha")),
            ft.DataColumn(ft.Text("Tipo")),
            ft.DataColumn(ft.Text("Cantidad")),
            ft.DataColumn(ft.Text("Observacion")),
        ],
        rows=[],
        column_spacing=14,
    )

    stock_table = ft.DataTable(
        columns=[
            ft.DataColumn(ft.Text("Cuenta")),
            ft.DataColumn(ft.Text("Insumo")),
            ft.DataColumn(ft.Text("Unidad")),
            ft.DataColumn(ft.Text("Stock actual")),
        ],
        rows=[],
        column_spacing=20,
    )

    tipo_dd = ft.Dropdown(
        label="Tipo",
        options=[ft.dropdown.Option(x) for x in MOVEMENT_TYPES],
        value="Ingreso",
        width=160,
    )
    insumo_dd = ft.Dropdown(
        label="Insumo",
        options=[ft.dropdown.Option(x) for x in insumo_options],
        value="Bidones de agua",
        width=260,
    )
    cantidad_tf = ft.TextField(label="Cantidad", width=130)
    unidad_dd = ft.Dropdown(
        label="Unidad",
        options=[ft.dropdown.Option(x) for x in unidad_options],
        value="UND",
        width=120,
    )
    responsable_dd = ft.Dropdown(
        label="Responsable",
        options=[ft.dropdown.Option(x) for x in RESPONSABLES],
        value="Erik Plasencia",
        width=220,
    )
    obs_dd = ft.Dropdown(
        label="Observacion",
        options=[ft.dropdown.Option(x) for x in OBS_OPTIONS],
        value="ABASTE",
        width=260,
        on_select=lambda e: update_obs_detail_state(e),
    )
    obs_detail_tf = ft.TextField(
        label="Detalle observacion",
        hint_text="Ejemplo: KCC -> COLOMBINA",
        expand=False,
        width=320,
        min_lines=1,
        max_lines=1,
        disabled=True,
    )
    report_period_dd = ft.Dropdown(
        label="Reporte",
        options=[
            ft.dropdown.Option("Diario"),
            ft.dropdown.Option("Semanal"),
            ft.dropdown.Option("Mensual"),
            ft.dropdown.Option("Anual"),
            ft.dropdown.Option("Comparativo"),
        ],
        value="Diario",
        width=180,
        on_select=lambda e: refresh_dashboard(),
    )
    report_text = ft.Text("", selectable=True)
    dashboard_insumo_dd = ft.Dropdown(
        label="Validar insumo",
        options=[ft.dropdown.Option(x) for x in INSUMO_CATALOG],
        value="Bidones de agua",
        width=220,
    )
    manage_insumo_name_tf = ft.TextField(label="Nombre del insumo", width=280)
    manage_initial_stock_tf = ft.TextField(label="Stock inicial", width=180, value="0")
    manage_stock_all_cb = ft.Checkbox(label="Todas", value=False)
    manage_stock_kcc_cb = ft.Checkbox(label="KCC", value=False)
    manage_stock_col_cb = ft.Checkbox(label="COLOMBINA", value=False)
    manage_stock_sin_cb = ft.Checkbox(label="DIAGEO/KAHAN", value=True)
    manage_delete_insumo_dd = ft.Dropdown(label="Insumo a eliminar", options=[], width=300)
    selected_id_text = ft.Text("ID seleccionado: ninguno")
    delete_id_dd = ft.Dropdown(label="ID a eliminar", options=[], width=180, on_select=lambda e: on_delete_id_select(e))
    sidebar_nav_col = ft.Column(spacing=8)
    sidebar_account_col = ft.Column(spacing=8)
    sidebar_insumo_col = ft.Column(spacing=8, scroll=ft.ScrollMode.AUTO)
    sidebar_account_title = ft.Text("Cuentas", color=ft.Colors.WHITE, weight=ft.FontWeight.BOLD, size=14)
    sidebar_insumo_title = ft.Text("Insumos", color=ft.Colors.WHITE70, size=12)
    hide_zero_stock_cb = ft.Checkbox(
        label="Ocultar sin stock (0)",
        value=False,
        label_style=ft.TextStyle(color=ft.Colors.WHITE70, size=12),
        check_color=ft.Colors.WHITE,
        fill_color=ft.Colors.BLUE_500,
    )
    summary_hide_zero_cb = ft.Checkbox(label="Ocultar sin stock (0)", value=False)
    dashboard_hide_zero_cb = ft.Checkbox(label="Ocultar sin stock (0)", value=False)
    stock_value_text = ft.Text("0", size=42, weight=ft.FontWeight.BOLD, color=ft.Colors.BLUE_900)
    stock_unit_text = ft.Text("UND", size=14, color=ft.Colors.BLUE_GREY_700)
    stock_image = ft.Image(src="", width=160, height=160, visible=False)
    stock_image_fallback = ft.Icon(ft.Icons.INVENTORY_2, size=90, color=ft.Colors.BLUE_GREY_300)
    card_shadow = [ft.BoxShadow(blur_radius=22, color=ft.Colors.with_opacity(0.12, ft.Colors.BLUE_GREY_700), offset=ft.Offset(0, 8))]
    summary_segment_row = ft.Row(spacing=8)
    summary_cards = ft.ResponsiveRow(spacing=10, run_spacing=10)
    stock_cache: dict[tuple[str, str], int] = {}
    disk_stock_cache: dict[str, dict] = {}
    action_modal_title = ft.Text("Confirmacion", size=18, weight=ft.FontWeight.W_700)
    action_modal_icon = ft.Icon(ft.Icons.CHECK_CIRCLE_OUTLINE, color=ft.Colors.GREEN_700, size=26)
    action_modal_message = ft.Text("", size=16, weight=ft.FontWeight.W_600)
    action_modal_layer = ft.Container(
        visible=False,
        expand=True,
        bgcolor=ft.Colors.with_opacity(0.35, ft.Colors.BLACK),
        alignment=ft.Alignment(0, 0),
    )
    loading_text = ft.Text("Cargando...", color=ft.Colors.WHITE, size=14, weight=ft.FontWeight.W_600)
    loading_layer = ft.Container(
        visible=False,
        expand=True,
        bgcolor=ft.Colors.with_opacity(0.2, ft.Colors.BLACK),
        alignment=ft.Alignment(0, 0),
        content=ft.Container(
            width=220,
            border_radius=12,
            bgcolor=ft.Colors.with_opacity(0.85, ft.Colors.BLUE_GREY_900),
            padding=12,
            content=ft.Row(
                [ft.ProgressRing(width=18, height=18, stroke_width=2, color=ft.Colors.WHITE), loading_text],
                spacing=10,
                alignment=ft.MainAxisAlignment.CENTER,
                vertical_alignment=ft.CrossAxisAlignment.CENTER,
            ),
        ),
    )

    def set_status(message: str, error: bool = False) -> None:
        status.value = message
        status.color = ft.Colors.RED_700 if error else ft.Colors.GREEN_700

    def _cache_key(insumo: str, cuenta: str) -> str:
        return f"{insumo}||{cuenta}"

    def load_disk_stock_cache() -> None:
        nonlocal disk_stock_cache
        try:
            if stock_cache_file.exists():
                raw = json.loads(stock_cache_file.read_text(encoding="utf-8"))
                if isinstance(raw, dict):
                    disk_stock_cache = raw
        except Exception:
            disk_stock_cache = {}

    def save_disk_stock_cache() -> None:
        try:
            stock_cache_file.write_text(json.dumps(disk_stock_cache, ensure_ascii=False), encoding="utf-8")
        except Exception:
            pass

    def save_ui_state() -> None:
        payload = {
            "active_account": active_account,
            "active_insumo": active_insumo,
            "hide_zero": bool(hide_zero_stock_cb.value),
            "excel_path": excel_path.value or "",
        }
        try:
            ui_state_file.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
        except Exception:
            pass

    def load_ui_state() -> None:
        nonlocal active_account, active_insumo
        try:
            if not ui_state_file.exists():
                return
            payload = json.loads(ui_state_file.read_text(encoding="utf-8"))
            if not isinstance(payload, dict):
                return
            saved_path = str(payload.get("excel_path", "")).strip()
            if saved_path:
                excel_path.value = saved_path
                update_catalog_from_base_dir(Path(saved_path))
            saved_hide = bool(payload.get("hide_zero", False))
            hide_zero_stock_cb.value = saved_hide
            summary_hide_zero_cb.value = saved_hide
            dashboard_hide_zero_cb.value = saved_hide
            saved_acc = str(payload.get("active_account", "")).strip()
            saved_ins = str(payload.get("active_insumo", "")).strip()
            if saved_acc in {RESUMEN_KEY, DASHBOARD_KEY, DATA_KEY, GESTION_KEY, CUENTAS_KEY, *ACCOUNTS}:
                active_account = saved_acc
            if saved_ins and saved_ins in INSUMO_CATALOG:
                active_insumo = saved_ins
        except Exception:
            pass

    def show_feedback_dialog(title: str, message: str, error: bool = False) -> None:
        bg = ft.Colors.RED_700 if error else ft.Colors.GREEN_700
        icon_name = ft.Icons.ERROR_OUTLINE if error else ft.Icons.CHECK_CIRCLE_OUTLINE
        page.snack_bar = ft.SnackBar(
            content=ft.Row(
                [
                    ft.Icon(icon_name, color=ft.Colors.WHITE, size=18),
                    ft.Text(f"{title}: {message}", color=ft.Colors.WHITE),
                ],
                spacing=8,
                tight=True,
            ),
            bgcolor=bg,
            duration=3000,
        )
        page.snack_bar.open = True
        page.update()

    def show_action_modal(title: str, message: str, error: bool = False) -> None:
        action_modal_title.value = title
        action_modal_message.value = message
        action_modal_icon.name = ft.Icons.ERROR_OUTLINE if error else ft.Icons.CHECK_CIRCLE_OUTLINE
        action_modal_icon.color = ft.Colors.RED_700 if error else ft.Colors.GREEN_700
        action_modal_layer.content = ft.Container(
            width=320,
            height=170,
            border_radius=14,
            bgcolor=ft.Colors.WHITE,
            padding=14,
            shadow=card_shadow,
            content=ft.Column(
                [
                    action_modal_title,
                    ft.Row(
                        [action_modal_icon, action_modal_message],
                        spacing=10,
                        alignment=ft.MainAxisAlignment.CENTER,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                    ft.Row(
                        [ft.Button("Aceptar", on_click=close_action_modal)],
                        alignment=ft.MainAxisAlignment.CENTER,
                    ),
                ],
                spacing=10,
                tight=True,
                horizontal_alignment=ft.CrossAxisAlignment.CENTER,
            ),
        )
        action_modal_layer.visible = True
        page.update()

    def close_action_modal(_: Optional[ft.ControlEvent] = None) -> None:
        action_modal_layer.visible = False
        page.update()

    def show_loading(message: str = "Cargando...") -> None:
        loading_text.value = message
        loading_layer.visible = True
        page.update()

    def hide_loading() -> None:
        loading_layer.visible = False
        page.update()

    def refresh_catalog_controls() -> None:
        nonlocal active_insumo
        insumo_dd.options = [ft.dropdown.Option(x) for x in INSUMO_CATALOG]
        dashboard_insumo_dd.options = [ft.dropdown.Option(x) for x in INSUMO_CATALOG]
        manage_delete_insumo_dd.options = [ft.dropdown.Option(x) for x in INSUMO_CATALOG]
        if INSUMO_CATALOG:
            if active_insumo not in INSUMO_CATALOG:
                active_insumo = INSUMO_CATALOG[0]
            if dashboard_insumo_dd.value not in INSUMO_CATALOG:
                dashboard_insumo_dd.value = INSUMO_CATALOG[0]
        else:
            active_insumo = None
            dashboard_insumo_dd.value = None
        manage_delete_insumo_dd.value = None

    def _db_path_from_excel(excel_file: Path) -> Path:
        safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", excel_file.stem).strip("_")
        return Path(__file__).resolve().parent / f"DB_MOVIMIENTOS_{safe_name}.xlsx"

    def selected_initial_accounts() -> list[str]:
        selected: list[str] = []
        if bool(manage_stock_kcc_cb.value):
            selected.append("KCC")
        if bool(manage_stock_col_cb.value):
            selected.append("COLOMBINA")
        if bool(manage_stock_sin_cb.value):
            selected.append("SINERGIAS")
        return selected

    def reset_manage_create_form() -> None:
        manage_insumo_name_tf.value = ""
        manage_initial_stock_tf.value = "0"
        manage_stock_all_cb.value = False
        manage_stock_kcc_cb.value = False
        manage_stock_col_cb.value = False
        manage_stock_sin_cb.value = False

    def on_toggle_all_accounts(_: ft.ControlEvent) -> None:
        checked = bool(manage_stock_all_cb.value)
        manage_stock_kcc_cb.value = checked
        manage_stock_col_cb.value = checked
        manage_stock_sin_cb.value = checked
        page.update()

    def on_toggle_single_account(_: ft.ControlEvent) -> None:
        vals = [bool(manage_stock_kcc_cb.value), bool(manage_stock_col_cb.value), bool(manage_stock_sin_cb.value)]
        manage_stock_all_cb.value = all(vals)
        page.update()

    manage_stock_all_cb.on_change = on_toggle_all_accounts
    manage_stock_kcc_cb.on_change = on_toggle_single_account
    manage_stock_col_cb.on_change = on_toggle_single_account
    manage_stock_sin_cb.on_change = on_toggle_single_account

    def create_insumo_assets(insumo_name: str, stock_inicial: int, stock_accounts: list[str]) -> tuple[bool, str]:
        base_dir = Path((excel_path.value or "").strip())
        if not base_dir.exists():
            return False, f"No existe la carpeta base: {base_dir}"
        if not insumo_name.strip():
            return False, "Ingresa el nombre del insumo."
        if stock_inicial < 0:
            return False, "El stock inicial no puede ser negativo."
        if not stock_accounts:
            return False, "Selecciona al menos una cuenta para el stock inicial."
        invalid = [x for x in stock_accounts if x not in ACCOUNTS]
        if invalid:
            return False, "Hay cuentas invalidas seleccionadas."

        display_name = insumo_name.strip()
        file_name = f"KARDEX {display_name.upper()} 2026.xlsx"
        kardex_path = base_dir / file_name
        if kardex_path.exists():
            return False, f"Ya existe el Kardex: {file_name}"

        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        accounts = [("KCC", "KCC"), ("COLOMBINA", "COLOMBINA"), ("SINERGIAS", "DIAGEO/KAHAN")]
        dark = PatternFill("solid", fgColor="0B2A6F")
        light = PatternFill("solid", fgColor="D9E2F3")
        white_font = Font(color="FFFFFF", bold=True)
        thin_side = Side(style="thin", color="1F2937")

        for acc_code, acc_label in accounts:
            ws = wb.create_sheet(f"{display_name.upper()} - {acc_label}"[:31])
            ws.merge_cells("C2:H2")
            ws["C2"] = f"CONTROL DE INGRESOS Y SALIDAS DE {display_name.upper()}"
            ws["C2"].fill = dark
            ws["C2"].font = Font(color="FFFFFF", bold=True, size=14)
            ws["C2"].alignment = Alignment(horizontal="center", vertical="center")

            ws["C4"] = "Fecha:"
            ws["D4"] = "=TODAY()"
            ws["E4"] = "Stock Inicial:"
            ws["G4"] = "Disponible:"
            for c in ("C4", "D4", "E4", "G4"):
                ws[c].fill = light
                ws[c].font = Font(bold=True)
            ws["D4"].number_format = "d/mm/yyyy"
            ws["H4"] = "=G710"

            ws.merge_cells("C6:H6")
            ws["C6"] = "KARDEX"
            ws["C6"].fill = dark
            ws["C6"].font = Font(color="FFFFFF", bold=True, size=14)
            ws["C6"].alignment = Alignment(horizontal="center", vertical="center")

            headers = ["SEMANA", "FECHA", "IN", "OUT", "SALDO", "OBS"]
            for i, h in enumerate(headers, start=3):
                cell = ws.cell(row=7, column=i, value=h)
                cell.fill = dark
                cell.font = white_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

            start_row = 11
            initial = stock_inicial if acc_code in stock_accounts else 0
            ws["F4"] = initial
            ws["H4"] = "=G710"
            ws.cell(row=start_row, column=4).value = datetime(datetime.now().year, 1, 2)
            ws.cell(row=start_row, column=4).number_format = "d/mm/yyyy"
            ws.cell(row=start_row, column=3).value = f'=IF(D{start_row}="","",TEXT(D{start_row},"dddd"))'
            ws.cell(row=start_row, column=7).value = initial
            ws.cell(row=start_row, column=8).value = "SALDO INICIAL"

            for r in range(start_row + 1, 711):
                ws.cell(row=r, column=3).value = f'=IF(D{r}="","",TEXT(D{r},"dddd"))'
                ws.cell(row=r, column=7).value = f'=IF(AND(D{r}="",E{r}="",F{r}=""),G{r-1},E{r}+G{r-1}-F{r})'
                ws.cell(row=r, column=4).number_format = "d/mm/yyyy"

            for r in range(8, 711):
                for col in range(3, 9):
                    ws.cell(row=r, column=col).border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

            ws.column_dimensions["C"].width = 12
            ws.column_dimensions["D"].width = 14
            ws.column_dimensions["E"].width = 10
            ws.column_dimensions["F"].width = 10
            ws.column_dimensions["G"].width = 10
            ws.column_dimensions["H"].width = 36

        wb.save(kardex_path)

        db_path = _db_path_from_excel(kardex_path)
        mov_df = pd.DataFrame(columns=MOV_COLUMNS)
        stock_df = pd.DataFrame(
            [
                {"cuenta": "KCC", "insumo": display_name, "unidad": "UND", "stock_actual": stock_inicial if "KCC" in stock_accounts else 0},
                {"cuenta": "COLOMBINA", "insumo": display_name, "unidad": "UND", "stock_actual": stock_inicial if "COLOMBINA" in stock_accounts else 0},
                {"cuenta": "SINERGIAS", "insumo": display_name, "unidad": "UND", "stock_actual": stock_inicial if "SINERGIAS" in stock_accounts else 0},
            ]
        )
        with pd.ExcelWriter(db_path, engine="openpyxl") as writer:
            mov_df.to_excel(writer, sheet_name=MOV_SHEET, index=False)
            stock_df.to_excel(writer, sheet_name=STOCK_SHEET, index=False)

        return True, f"Insumo creado: {display_name} | Kardex: {kardex_path.name} | DB: {db_path.name}"

    def on_create_insumo(_: ft.ControlEvent) -> None:
        raw_name = (manage_insumo_name_tf.value or "").strip()
        stock_accounts = selected_initial_accounts()
        try:
            stock_ini = int(float(str(manage_initial_stock_tf.value or "0").replace(",", ".")))
        except Exception:
            set_status("Stock inicial invalido.", error=True)
            show_feedback_dialog("Creacion", "Stock inicial invalido.", error=True)
            return

        ok, msg = create_insumo_assets(raw_name, stock_ini, stock_accounts)
        set_status(msg, error=not ok)
        if ok:
            show_action_modal("Insumo creado", "Insumo creado", error=False)
        else:
            show_action_modal("Error al crear insumo", msg, error=True)
        if ok:
            clear_stock_cache()
            update_catalog_from_base_dir(Path((excel_path.value or "").strip()))
            refresh_catalog_controls()
            update_insumo_options()
            refresh_sidebar()
            refresh_tables()
            reset_manage_create_form()
        page.update()

    def on_delete_insumo(_: ft.ControlEvent) -> None:
        nonlocal active_insumo, store
        selected = (manage_delete_insumo_dd.value or "").strip()
        if not selected:
            set_status("Selecciona un insumo para eliminar.", error=True)
            show_feedback_dialog("Eliminacion", "Selecciona un insumo para eliminar.", error=True)
            return

        base_dir = Path((excel_path.value or "").strip())
        file_name = INSUMO_FILE_MAP.get(selected)
        if not file_name:
            set_status(f"No existe mapeo de archivo para {selected}.", error=True)
            show_feedback_dialog("Eliminacion", f"No existe mapeo de archivo para {selected}.", error=True)
            return

        kardex_path = base_dir / file_name
        db_path = _db_path_from_excel(kardex_path)
        try:
            if kardex_path.exists():
                kardex_path.unlink()
            if db_path.exists():
                db_path.unlink()
        except Exception as exc:
            msg = f"No se pudo eliminar {selected}: {exc}"
            set_status(msg, error=True)
            show_feedback_dialog("Error de eliminacion", msg, error=True)
            page.update()
            return

        update_catalog_from_base_dir(base_dir)
        clear_stock_cache()
        refresh_catalog_controls()
        if active_insumo == selected:
            active_insumo = INSUMO_CATALOG[0] if INSUMO_CATALOG else None
            store = None
        update_insumo_options()
        refresh_sidebar()
        refresh_tables()
        msg = f"Insumo eliminado: {selected}"
        set_status(msg)
        show_action_modal("Insumo eliminado", "Insumo eliminado", error=False)
        page.update()

    def _resolve_excel_for_insumo(insumo: str) -> Optional[Path]:
        base_dir = Path((excel_path.value or "").strip())
        file_name = INSUMO_FILE_MAP.get(insumo)
        if not file_name:
            return None
        target = base_dir / file_name
        return target

    def ensure_store_for_active_insumo() -> tuple[bool, Optional[str]]:
        nonlocal store
        if not active_insumo:
            return False, "Selecciona un insumo."
        target = _resolve_excel_for_insumo(active_insumo)
        if target is None:
            return False, f"No existe mapeo de Excel para insumo: {active_insumo}"
        if not target.exists():
            return False, f"No existe el archivo del insumo: {target}"
        if store is None or store.excel_path != target:
            safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", target.stem).strip("_")
            db_path = Path(__file__).resolve().parent / f"DB_MOVIMIENTOS_{safe_name}.xlsx"
            store = InventoryStore(target, db_path=db_path)
            store.ensure_file()
        return True, None

    def collect_all_movements() -> pd.DataFrame:
        base_dir = Path((excel_path.value or "").strip())
        all_frames: list[pd.DataFrame] = []
        for insumo, file_name in INSUMO_FILE_MAP.items():
            path = base_dir / file_name
            if not path.exists():
                continue
            safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", path.stem).strip("_")
            db_path = Path(__file__).resolve().parent / f"DB_MOVIMIENTOS_{safe_name}.xlsx"
            tmp_store = InventoryStore(path, db_path=db_path)
            mov = tmp_store.read_movements()
            if mov.empty:
                continue
            if "insumo" in mov.columns:
                mov["insumo"] = mov["insumo"].fillna(insumo).replace("", insumo)
            all_frames.append(mov)
        if not all_frames:
            return pd.DataFrame(columns=MOV_COLUMNS)
        return pd.concat(all_frames, ignore_index=True)

    def _stock_for_summary(insumo: str, cuenta: str) -> int:
        try:
            target = _resolve_excel_for_insumo(insumo)
            if target is None or not target.exists():
                return 0
            safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", target.stem).strip("_")
            db_path = Path(__file__).resolve().parent / f"DB_MOVIMIENTOS_{safe_name}.xlsx"
            tmp_store = InventoryStore(target, db_path=db_path)
            stock_df = tmp_store.read_stock(cuenta=cuenta, insumo=insumo)
            if stock_df.empty:
                return 0
            return int(round(float(stock_df.iloc[0]["stock_actual"])))
        except Exception:
            return 0

    def clear_stock_cache() -> None:
        stock_cache.clear()
        disk_stock_cache.clear()
        save_disk_stock_cache()

    def get_cached_stock(insumo: str, cuenta: str) -> int:
        key_tuple = (insumo, cuenta)
        if key_tuple in stock_cache:
            return stock_cache[key_tuple]
        target = _resolve_excel_for_insumo(insumo)
        mtime = None
        try:
            if target and target.exists():
                mtime = int(target.stat().st_mtime)
        except Exception:
            mtime = None
        key = _cache_key(insumo, cuenta)
        cached = disk_stock_cache.get(key, {})
        if mtime is not None and isinstance(cached, dict) and cached.get("mtime") == mtime:
            val = int(cached.get("value", 0))
            stock_cache[key_tuple] = val
            return val
        val = _stock_for_summary(insumo, cuenta)
        stock_cache[key_tuple] = val
        if mtime is not None:
            disk_stock_cache[key] = {"value": val, "mtime": mtime}
            save_disk_stock_cache()
        return val

    def visible_insumos_for_account(account: str) -> list[str]:
        opts = INSUMOS_BY_ACCOUNT.get(account, INSUMO_CATALOG)
        if not bool(hide_zero_stock_cb.value):
            return opts[:]
        visible = [ins for ins in opts if get_cached_stock(ins, account) > 0]
        return visible

    def select_summary_account(account: str) -> None:
        nonlocal summary_account
        summary_account = account
        refresh_summary()
        page.update()

    def refresh_summary() -> None:
        summary_segment_row.controls = []
        for acc in ACCOUNTS:
            summary_segment_row.controls.append(
                ft.Button(
                    ACCOUNT_LABELS.get(acc, acc),
                    on_click=lambda e, a=acc: select_summary_account(a),
                    style=ft.ButtonStyle(
                        shape=ft.RoundedRectangleBorder(radius=12),
                        bgcolor=ft.Colors.BLUE_600 if acc == summary_account else ft.Colors.BLUE_GREY_100,
                        color=ft.Colors.WHITE if acc == summary_account else ft.Colors.BLUE_GREY_800,
                    ),
                )
            )

        summary_cards.controls = []
        for ins in INSUMO_CATALOG:
            stock_val = get_cached_stock(ins, summary_account)
            if bool(hide_zero_stock_cb.value) and stock_val <= 0:
                continue
            if stock_val <= 5:
                status_text = "CRITICO"
                status_bg = ft.Colors.RED_100
                status_color = ft.Colors.RED_800
                card_border = ft.Colors.RED_300
                value_color = ft.Colors.RED_700
            elif stock_val <= 10:
                status_text = "BAJO"
                status_bg = ft.Colors.ORANGE_100
                status_color = ft.Colors.ORANGE_900
                card_border = ft.Colors.ORANGE_300
                value_color = ft.Colors.ORANGE_800
            else:
                status_text = "NORMAL"
                status_bg = ft.Colors.GREEN_100
                status_color = ft.Colors.GREEN_900
                card_border = ft.Colors.GREEN_300
                value_color = ft.Colors.GREEN_800
            summary_cards.controls.append(
                ft.Container(
                    col={"sm": 6, "md": 4, "xl": 3},
                    border_radius=14,
                    bgcolor=ft.Colors.WHITE,
                    shadow=card_shadow,
                    border=ft.Border.all(1.4, card_border),
                    padding=12,
                    content=ft.Column(
                        [
                            ft.Text(ins, weight=ft.FontWeight.W_600, color=ft.Colors.BLUE_GREY_800),
                            ft.Text(str(stock_val), size=28, weight=ft.FontWeight.BOLD, color=value_color),
                            ft.Text("UND", size=12, color=ft.Colors.BLUE_GREY_500),
                            ft.Container(
                                bgcolor=status_bg,
                                border_radius=10,
                                padding=ft.Padding.symmetric(horizontal=8, vertical=4),
                                content=ft.Text(status_text, size=11, weight=ft.FontWeight.W_700, color=status_color),
                            ),
                        ],
                        spacing=2,
                    ),
                )
            )
        if not summary_cards.controls:
            summary_cards.controls = [
                ft.Container(
                    col={"sm": 12, "md": 12, "xl": 12},
                    padding=12,
                    content=ft.Text("Sin insumos con stock disponible.", color=ft.Colors.BLUE_GREY_600),
                )
            ]

    def update_stock_image(insumo: Optional[str]) -> None:
        if not insumo:
            stock_image.visible = False
            stock_image_fallback.visible = True
            return
        assets_dir = Path(__file__).resolve().parent / "assets" / "insumos"
        file_name = INSUMO_IMAGE_FILE_MAP.get(insumo)
        img_path: Optional[Path] = None

        if file_name:
            candidate = assets_dir / file_name
            if candidate.exists():
                img_path = candidate

        if img_path is None and assets_dir.exists():
            keywords = INSUMO_IMAGE_KEYWORDS.get(insumo, [])
            files = [p for p in assets_dir.iterdir() if p.is_file() and p.suffix.lower() in {".png", ".jpg", ".jpeg", ".webp"}]
            for p in files:
                norm_name = InventoryStore._normalize_name(p.stem).lower()
                if any(k in norm_name for k in keywords):
                    img_path = p
                    break

        if img_path is not None and img_path.exists():
            stock_image.src = str(img_path)
            stock_image.visible = True
            stock_image_fallback.visible = False
        else:
            stock_image.visible = False
            stock_image_fallback.visible = True

    def mark_insumo_validated(_: ft.ControlEvent) -> None:
        ins = (dashboard_insumo_dd.value or "").strip()
        if not ins:
            set_status("Selecciona un insumo para marcar validado.", error=True)
            page.update()
            return
        validated_insumos.add(ins)
        set_status(f"Insumo validado: {ins}. Se usara base DB como fuente principal de stock.")
        refresh_tables()
        page.update()

    def update_insumo_options(_: Optional[ft.ControlEvent] = None) -> None:
        nonlocal active_insumo
        if not active_account or active_account not in ACCOUNTS:
            account_dd.value = None
            insumo_dd.value = None
            insumo_dd.options = []
            return
        account = active_account
        account_dd.value = account
        filter_account_dd.value = account
        opts = visible_insumos_for_account(account)
        if bool(hide_zero_stock_cb.value) and not opts:
            # Evita que la UI quede vacia: vuelve a mostrar todos.
            hide_zero_stock_cb.value = False
            summary_hide_zero_cb.value = False
            dashboard_hide_zero_cb.value = False
            opts = INSUMOS_BY_ACCOUNT.get(account, INSUMO_CATALOG)
        insumo_dd.options = [ft.dropdown.Option(x) for x in opts]
        if active_insumo not in opts:
            active_insumo = opts[0] if opts else ""
        insumo_dd.value = active_insumo

    def update_obs_detail_state(_: Optional[ft.ControlEvent] = None) -> None:
        obs_kind = (obs_dd.value or "ABASTE").upper()
        needs_detail = obs_kind in {"PRESTAMO A OTRA CUENTA", "RECEPCION DE MERCADERIA"}
        obs_detail_tf.disabled = not needs_detail
        if not needs_detail:
            obs_detail_tf.value = ""
        page.update()

    def on_delete_id_select(_: Optional[ft.ControlEvent] = None) -> None:
        nonlocal selected_movement_id
        raw = (delete_id_dd.value or "").strip()
        if raw.isdigit():
            selected_movement_id = int(raw)
            selected_id_text.value = f"ID seleccionado: {selected_movement_id}"
        else:
            selected_movement_id = None
            selected_id_text.value = "ID seleccionado: ninguno"
        page.update()

    def refresh_sidebar() -> None:
        sidebar_insumo_title.value = "Insumos"
        current_section = (
            RESUMEN_KEY
            if active_account == RESUMEN_KEY
            else DASHBOARD_KEY
            if active_account == DASHBOARD_KEY
            else DATA_KEY
            if active_account == DATA_KEY
            else GESTION_KEY
            if active_account == GESTION_KEY
            else CUENTAS_KEY
        )
        sidebar_nav_col.controls = [
            ft.IconButton(
                icon=ft.Icons.SUMMARIZE,
                tooltip="Resumen",
                on_click=lambda e: select_nav_section(RESUMEN_KEY),
                icon_color=ft.Colors.LIGHT_BLUE_200 if current_section == RESUMEN_KEY else ft.Colors.WHITE,
            ),
            ft.IconButton(
                icon=ft.Icons.INSIGHTS,
                tooltip="Dashboards",
                on_click=lambda e: select_nav_section(DASHBOARD_KEY),
                icon_color=ft.Colors.DEEP_ORANGE_400 if current_section == DASHBOARD_KEY else ft.Colors.WHITE,
            ),
            ft.IconButton(
                icon=ft.Icons.STORAGE,
                tooltip="Datos",
                on_click=lambda e: select_nav_section(DATA_KEY),
                icon_color=ft.Colors.TEAL_300 if current_section == DATA_KEY else ft.Colors.WHITE,
            ),
            ft.IconButton(
                icon=ft.Icons.SETTINGS_SUGGEST,
                tooltip="Gestion de insumos",
                on_click=lambda e: select_nav_section(GESTION_KEY),
                icon_color=ft.Colors.AMBER_300 if current_section == GESTION_KEY else ft.Colors.WHITE,
            ),
            ft.IconButton(
                icon=ft.Icons.ACCOUNT_BALANCE,
                tooltip="Cuentas",
                on_click=lambda e: select_nav_section(CUENTAS_KEY),
                icon_color=ft.Colors.BLUE_200 if current_section == CUENTAS_KEY else ft.Colors.WHITE,
            ),
        ]

        sidebar_account_col.controls = []
        for acc in ACCOUNTS:
            sidebar_account_col.controls.append(
                ft.Button(
                    ACCOUNT_LABELS.get(acc, acc),
                    icon=ft.Icons.ACCOUNT_BALANCE,
                    on_click=lambda e, a=acc: select_account(a),
                    width=230,
                    style=ft.ButtonStyle(
                        shape=ft.RoundedRectangleBorder(radius=14),
                        padding=ft.Padding.symmetric(horizontal=14, vertical=12),
                        bgcolor=ft.Colors.BLUE_600 if acc == active_account else ft.Colors.with_opacity(0.18, ft.Colors.WHITE),
                        color=ft.Colors.WHITE,
                    ),
                )
            )
        sidebar_insumo_col.controls = []
        if not active_account or active_account not in ACCOUNTS:
            return
        insumos_visible = visible_insumos_for_account(active_account)

        if bool(hide_zero_stock_cb.value) and not insumos_visible:
            sidebar_insumo_col.controls.append(
                ft.Text("Sin stock disponible. Desmarca 'Ocultar sin stock (0)' para ver todos.", color=ft.Colors.WHITE60, size=12)
            )
            return

        for ins in insumos_visible:
            sidebar_insumo_col.controls.append(
                ft.Button(
                    ins,
                    icon=ft.Icons.INVENTORY_2,
                    on_click=lambda e, i=ins: select_sidebar_insumo(i),
                    width=210,
                    style=ft.ButtonStyle(
                        shape=ft.RoundedRectangleBorder(radius=12),
                        padding=ft.Padding.symmetric(horizontal=12, vertical=11),
                        bgcolor=ft.Colors.INDIGO_400 if ins == active_insumo else ft.Colors.with_opacity(0.16, ft.Colors.WHITE),
                        color=ft.Colors.WHITE,
                    ),
                )
            )

    def on_toggle_hide_zero_stock(_: ft.ControlEvent) -> None:
        show_loading("Actualizando vista...")
        try:
            enabled = bool(hide_zero_stock_cb.value)
            summary_hide_zero_cb.value = enabled
            dashboard_hide_zero_cb.value = enabled
            update_insumo_options()
            if active_account in ACCOUNTS and (not active_insumo or str(active_insumo).strip() == ""):
                opts = INSUMOS_BY_ACCOUNT.get(active_account, INSUMO_CATALOG)
                if opts:
                    active_insumo_candidate = opts[0]
                    select_sidebar_insumo(active_insumo_candidate)
                    save_ui_state()
                    return
            refresh_sidebar()
            if active_account == RESUMEN_KEY:
                refresh_summary()
            if active_account == DASHBOARD_KEY:
                refresh_dashboard()
            refresh_visibility()
            refresh_tables()
            save_ui_state()
            page.update()
        finally:
            hide_loading()

    def on_toggle_summary_hide_zero(_: ft.ControlEvent) -> None:
        show_loading("Actualizando vista...")
        try:
            enabled = bool(summary_hide_zero_cb.value)
            hide_zero_stock_cb.value = enabled
            dashboard_hide_zero_cb.value = enabled
            update_insumo_options()
            refresh_sidebar()
            refresh_summary()
            if active_account == DASHBOARD_KEY:
                refresh_dashboard()
            refresh_visibility()
            refresh_tables()
            save_ui_state()
            page.update()
        finally:
            hide_loading()

    def on_toggle_dashboard_hide_zero(_: ft.ControlEvent) -> None:
        show_loading("Actualizando vista...")
        try:
            enabled = bool(dashboard_hide_zero_cb.value)
            hide_zero_stock_cb.value = enabled
            summary_hide_zero_cb.value = enabled
            update_insumo_options()
            refresh_sidebar()
            if active_account == RESUMEN_KEY:
                refresh_summary()
            refresh_dashboard()
            refresh_visibility()
            refresh_tables()
            save_ui_state()
            page.update()
        finally:
            hide_loading()

    hide_zero_stock_cb.on_change = on_toggle_hide_zero_stock
    summary_hide_zero_cb.on_change = on_toggle_summary_hide_zero
    dashboard_hide_zero_cb.on_change = on_toggle_dashboard_hide_zero

    def select_nav_section(section: str) -> None:
        nonlocal active_account, active_insumo, selected_movement_id
        selected_movement_id = None
        active_insumo = None
        active_account = section
        update_insumo_options()
        refresh_sidebar()
        refresh_visibility()
        if active_account == DASHBOARD_KEY:
            refresh_dashboard()
        if active_account == RESUMEN_KEY:
            refresh_summary()
        refresh_tables()
        save_ui_state()

    def select_account(account: str) -> None:
        nonlocal active_account, active_insumo, selected_movement_id
        show_loading("Cargando cuenta...")
        try:
            active_account = account
            selected_movement_id = None
            current_visible = visible_insumos_for_account(account)
            if not current_visible:
                # Si el filtro deja vacio, forzamos vista operativa mostrando todos.
                hide_zero_stock_cb.value = False
                summary_hide_zero_cb.value = False
                dashboard_hide_zero_cb.value = False
                current_visible = INSUMOS_BY_ACCOUNT.get(account, INSUMO_CATALOG)
            active_insumo = current_visible[0] if current_visible else None
            update_insumo_options()
            refresh_sidebar()
            refresh_visibility()
            if active_account == DASHBOARD_KEY:
                refresh_dashboard()
            refresh_tables()
            # Si hay insumo disponible, abrimos directamente la vista de trabajo.
            if active_insumo:
                refresh_visibility()
                refresh_tables()
            save_ui_state()
        finally:
            hide_loading()

    def select_sidebar_insumo(insumo: str) -> None:
        nonlocal active_insumo, selected_movement_id
        show_loading("Cargando insumo...")
        try:
            active_insumo = insumo
            dashboard_insumo_dd.value = insumo
            selected_movement_id = None
            update_insumo_options()
            refresh_sidebar()
            refresh_visibility()
            refresh_tables()
            save_ui_state()
        finally:
            hide_loading()

    def build_report_text(movements: pd.DataFrame) -> str:
        if movements.empty:
            return "Reporte: sin movimientos."
        now = datetime.now()
        period = report_period_dd.value or "Diario"
        m = movements.copy()
        m["fecha"] = pd.to_datetime(m["fecha"], errors="coerce")
        m = m[m["fecha"].notna()]
        if period == "Diario":
            m = m[m["fecha"].dt.date == now.date()]
        elif period == "Semanal":
            m = m[m["fecha"].dt.isocalendar().week == now.isocalendar().week]
            m = m[m["fecha"].dt.year == now.year]
        elif period == "Mensual":
            m = m[(m["fecha"].dt.month == now.month) & (m["fecha"].dt.year == now.year)]
        elif period == "Anual":
            m = m[m["fecha"].dt.year == now.year]
        elif period == "Comparativo":
            this_month = m[(m["fecha"].dt.month == now.month) & (m["fecha"].dt.year == now.year)]["cantidad"].sum()
            prev_month_num = 12 if now.month == 1 else now.month - 1
            prev_month_year = now.year - 1 if now.month == 1 else now.year
            prev_month = m[(m["fecha"].dt.month == prev_month_num) & (m["fecha"].dt.year == prev_month_year)]["cantidad"].sum()
            return f"Comparativo mensual: actual={money_like(float(this_month))} | previo={money_like(float(prev_month))} | delta={money_like(float(this_month - prev_month))}"

        total = float(pd.to_numeric(m["cantidad"], errors="coerce").fillna(0.0).sum()) if not m.empty else 0.0
        by_type = m.groupby("tipo")["cantidad"].sum().to_dict() if not m.empty else {}
        parts = [f"{k}: {money_like(float(v))}" for k, v in by_type.items()]
        return f"Reporte {period}: total={money_like(total)} | " + " | ".join(parts)

    def refresh_dashboard() -> None:
        movements = collect_all_movements()
        filtered_insumos: list[str] = []
        for ins in INSUMO_CATALOG:
            if not bool(hide_zero_stock_cb.value):
                filtered_insumos.append(ins)
                continue
            total_stock = sum(get_cached_stock(ins, acc) for acc in ACCOUNTS)
            if total_stock > 0:
                filtered_insumos.append(ins)
        dashboard_insumo_dd.options = [ft.dropdown.Option(x) for x in filtered_insumos]
        if filtered_insumos:
            if dashboard_insumo_dd.value not in filtered_insumos:
                dashboard_insumo_dd.value = filtered_insumos[0]
        else:
            dashboard_insumo_dd.value = None

        if movements.empty:
            report_text.value = "Carga/actualiza la base para ver el dashboard."
            page.update()
            return
        selected_insumo = (dashboard_insumo_dd.value or "").strip()
        if selected_insumo:
            movements = movements[movements["insumo"].astype(str) == selected_insumo]
        needle = (stock_item_filter.value or "").strip().lower()
        if needle:
            movements = movements[movements["insumo"].astype(str).str.lower().str.contains(needle, na=False)]
        if movements.empty:
            report_text.value = "Sin datos para los filtros seleccionados."
            page.update()
            return
        report_text.value = build_report_text(movements)
        page.update()

    def refresh_tables() -> None:
        nonlocal store, selected_movement_id
        if active_account == DASHBOARD_KEY:
            return
        if not active_account or not active_insumo:
            stock_value_text.value = "0"
            stock_unit_text.value = "UND"
            update_stock_image(active_insumo)
            mov_table.rows = []
            delete_id_dd.options = []
            delete_id_dd.value = None
            selected_id_text.value = "ID seleccionado: ninguno"
            refresh_sidebar()
            page.update()
            return
        ok_store, err_store = ensure_store_for_active_insumo()
        if not ok_store or store is None:
            set_status(err_store or "No se pudo resolver el Excel del insumo.", error=True)
            stock_value_text.value = "0"
            stock_unit_text.value = "UND"
            update_stock_image(active_insumo)
            mov_table.rows = []
            delete_id_dd.options = []
            delete_id_dd.value = None
            selected_id_text.value = "ID seleccionado: ninguno"
            refresh_sidebar()
            page.update()
            return

        selected_account = active_account
        selected_item = active_insumo

        movements = store.read_movements()
        stock = store.read_stock(cuenta=selected_account, insumo=selected_item)

        movements = movements[movements["cuenta"] == selected_account]
        if active_insumo:
            movements = movements[movements["insumo"].astype(str) == active_insumo]

        latest_ingresos = (
            movements[movements["tipo"].astype(str).str.lower() == "ingreso"]
            .sort_values("fecha", ascending=False)
            .head(10)
            if not movements.empty
            else pd.DataFrame()
        )
        ingreso_ids = (
            pd.to_numeric(latest_ingresos["id_mov"], errors="coerce").dropna().astype(int).tolist()
            if not latest_ingresos.empty
            else []
        )
        delete_id_dd.options = [
            ft.dropdown.Option(
                key=str(int(row.id_mov)),
                text=f"ID {int(row.id_mov)} | {ACCOUNT_LABELS.get(str(row.cuenta).upper(), row.cuenta)} | {row.fecha.strftime('%d/%m %H:%M') if pd.notna(row.fecha) else ''} | {money_like(float(row.cantidad))} {row.unidad}",
            )
            for row in latest_ingresos.itertuples(index=False)
        ]
        if selected_movement_id is not None and selected_movement_id in ingreso_ids:
            delete_id_dd.value = str(selected_movement_id)
        elif delete_id_dd.value not in [str(i) for i in ingreso_ids]:
            delete_id_dd.value = None

        if not stock.empty:
            stock_value_text.value = int_like(float(stock.iloc[0]["stock_actual"]))
            stock_unit_text.value = str(stock.iloc[0].get("unidad", "UND"))
        else:
            stock_value_text.value = "0"
            stock_unit_text.value = "UND"
        update_stock_image(active_insumo)

        last_mov = movements.sort_values("fecha", ascending=False).head(200)
        mov_table.rows = [
            ft.DataRow(
                selected=(selected_movement_id == int(row.id_mov)),
                on_select_change=(lambda e, rid=int(row.id_mov): select_movement_row(rid)),
                cells=[
                    ft.DataCell(ft.Text(str(int(row.id_mov)))),
                    ft.DataCell(ft.Text(row.fecha.strftime("%Y-%m-%d %H:%M") if pd.notna(row.fecha) else "")),
                    ft.DataCell(ft.Text(str(row.tipo))),
                    ft.DataCell(ft.Text(int_like(float(row.cantidad)))),
                    ft.DataCell(ft.Text(str(row.observacion))),
                ]
            )
            for row in last_mov.itertuples(index=False)
        ]
        selected_id_text.value = f"ID seleccionado: {selected_movement_id if selected_movement_id is not None else 'ninguno'}"
        refresh_sidebar()
        page.update()

    def select_movement_row(movement_id: int) -> None:
        nonlocal selected_movement_id
        selected_movement_id = movement_id
        selected_id_text.value = f"ID seleccionado: {movement_id}"
        delete_id_dd.value = str(movement_id)
        page.update()

    def load_excel(_: ft.ControlEvent) -> None:
        nonlocal store, active_insumo
        try:
            base_dir = Path((excel_path.value or "").strip())
            if not base_dir.exists():
                raise FileNotFoundError(f"No existe la carpeta base: {base_dir}")
            catalog_total = update_catalog_from_base_dir(base_dir)
            refresh_catalog_controls()
            missing = []
            for file_name in INSUMO_FILE_MAP.values():
                if not (base_dir / file_name).exists():
                    missing.append(file_name)
            if missing:
                set_status(
                    f"Carpeta cargada ({catalog_total} insumos) con faltantes: " + ", ".join(missing),
                    error=True,
                )
            else:
                set_status(f"Carpeta base cargada: {base_dir} | Insumos detectados: {catalog_total}")
            clear_stock_cache()
            if active_insumo:
                ensure_store_for_active_insumo()
            update_insumo_options()
            refresh_sidebar()
            refresh_tables()
            save_ui_state()
        except Exception as exc:
            set_status(f"No se pudo cargar la carpeta base: {exc}", error=True)
        page.update()

    def refresh_data(_: ft.ControlEvent) -> None:
        base_dir = Path((excel_path.value or "").strip())
        if not base_dir.exists():
            set_status("Primero carga una carpeta base valida.", error=True)
            show_action_modal("Error de actualizacion", "Primero carga una carpeta base valida.", error=True)
            page.update()
            return

        selected_insumo = (dashboard_insumo_dd.value or active_insumo or "Bidones de agua").strip()
        file_name = INSUMO_FILE_MAP.get(selected_insumo)
        if not file_name:
            set_status(f"No hay archivo configurado para {selected_insumo}.", error=True)
            show_action_modal("Error de actualizacion", f"No hay archivo configurado para {selected_insumo}.", error=True)
            page.update()
            return
        path = base_dir / file_name
        if not path.exists():
            set_status(f"No existe archivo del insumo {selected_insumo}: {path}", error=True)
            show_action_modal("Error de actualizacion", f"No existe archivo del insumo {selected_insumo}.", error=True)
            page.update()
            return

        safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", path.stem).strip("_")
        db_path = Path(__file__).resolve().parent / f"DB_MOVIMIENTOS_{safe_name}.xlsx"
        tmp_store = InventoryStore(path, db_path=db_path)
        ok, msg = tmp_store.import_legacy_history(selected_insumo)
        set_status(f"{selected_insumo} (enero a hoy): {msg}", error=not ok)
        if ok:
            clear_stock_cache()
            show_action_modal("Actualizacion completada", "Actualizacion completada", error=False)
        else:
            show_action_modal("Error de actualizacion", f"{selected_insumo}: {msg}", error=True)
        if active_insumo:
            ensure_store_for_active_insumo()
            refresh_tables()
        page.update()

    def refresh_active_from_master(_: ft.ControlEvent) -> None:
        if not active_insumo:
            set_status("Selecciona un insumo para actualizar.", error=True)
            show_action_modal("Error de actualizacion", "Selecciona un insumo para actualizar.", error=True)
            page.update()
            return
        dashboard_insumo_dd.value = active_insumo
        refresh_data(_)

    def apply_filters(_: ft.ControlEvent) -> None:
        refresh_dashboard()

    async def close_session(_: ft.ControlEvent) -> None:
        try:
            await page.window.close()
        except Exception:
            await page.window.destroy()

    blank_panel = ft.Container(
        expand=True,
        border_radius=16,
        bgcolor=ft.Colors.WHITE,
        shadow=card_shadow,
        border=ft.Border.all(1, ft.Colors.BLUE_GREY_100),
        padding=30,
        content=ft.Column(
            [
                ft.Text("Selecciona una cuenta en el panel izquierdo", size=18, color=ft.Colors.BLUE_GREY_600),
                ft.Text("Luego elige un insumo para abrir el registro de movimientos.", color=ft.Colors.BLUE_GREY_500),
            ],
            alignment=ft.MainAxisAlignment.CENTER,
            horizontal_alignment=ft.CrossAxisAlignment.CENTER,
        ),
    )

    def refresh_visibility() -> None:
        is_summary = active_account == RESUMEN_KEY
        is_dashboard = active_account == DASHBOARD_KEY
        is_data = active_account == DATA_KEY
        is_gestion = active_account == GESTION_KEY
        is_cuentas = active_account == CUENTAS_KEY or active_account in ACCOUNTS or not active_account
        has_account = active_account in ACCOUNTS
        has_insumo = has_account and active_insumo is not None and str(active_insumo).strip() != ""
        insumo_sidebar.visible = is_cuentas
        blank_panel.visible = (not is_summary) and (not is_dashboard) and (not is_data) and (not is_gestion) and (not has_insumo)
        summary_panel.visible = is_summary
        dashboard_panel.visible = is_dashboard
        data_panel.visible = is_data
        gestion_panel.visible = is_gestion
        work_panel.visible = has_insumo

    def clear_form() -> None:
        tipo_dd.value = "Ingreso"
        insumo_dd.value = active_insumo
        cantidad_tf.value = ""
        unidad_dd.value = "UND"
        responsable_dd.value = "Erik Plasencia"
        obs_dd.value = "ABASTE"
        obs_detail_tf.value = ""
        obs_detail_tf.disabled = True

    def save_movement(_: ft.ControlEvent) -> None:
        nonlocal store
        if not active_account or not active_insumo:
            msg = "Selecciona cuenta e insumo antes de registrar movimiento."
            set_status(msg, error=True)
            show_action_modal("Error al guardar movimiento", msg, error=True)
            page.update()
            return
        ok_store, err_store = ensure_store_for_active_insumo()
        if not ok_store or store is None:
            msg = err_store or "No se pudo resolver el Excel del insumo."
            set_status(msg, error=True)
            show_action_modal("Error al guardar movimiento", msg, error=True)
            page.update()
            return

        insumo = active_insumo
        unidad = (unidad_dd.value or "UND").strip()
        cuenta = active_account

        if cuenta not in ACCOUNTS:
            msg = "Selecciona una cuenta valida para registrar."
            set_status(msg, error=True)
            show_action_modal("Error al guardar movimiento", msg, error=True)
            page.update()
            return

        if not insumo:
            msg = "El campo Insumo es obligatorio."
            set_status(msg, error=True)
            show_action_modal("Error al guardar movimiento", msg, error=True)
            page.update()
            return

        try:
            cantidad = float(str(cantidad_tf.value).replace(",", "."))
        except Exception:
            msg = "Cantidad invalida."
            set_status(msg, error=True)
            show_action_modal("Error al guardar movimiento", msg, error=True)
            page.update()
            return

        movement = Movement(
            cuenta=cuenta,
            tipo=tipo_dd.value or "Ingreso",
            insumo=insumo,
            cantidad=cantidad,
            unidad=unidad,
            lote="",
            documento="",
            responsable=(responsable_dd.value or "").strip(),
            observacion=((obs_dd.value or "ABASTE").strip() + (f": {obs_detail_tf.value.strip()}" if obs_detail_tf.value.strip() else "")),
            fecha=datetime.now(),
        )

        ok, msg = store.register(movement)
        set_status(msg, error=not ok)
        if ok:
            clear_stock_cache()
            show_action_modal("Movimiento guardado", "Movimiento guardado", error=False)
        else:
            show_action_modal("Error al guardar movimiento", msg, error=True)
        if ok:
            clear_form()
            refresh_tables()
        page.update()

    def delete_selected(_: ft.ControlEvent) -> None:
        nonlocal store, selected_movement_id
        ok_store, err_store = ensure_store_for_active_insumo()
        if not ok_store or store is None:
            set_status(err_store or "No se pudo resolver el Excel del insumo.", error=True)
            page.update()
            return
        if selected_movement_id is None:
            raw = (delete_id_dd.value or "").strip()
            if raw.isdigit():
                selected_movement_id = int(raw)

        if selected_movement_id is None:
            set_status("Selecciona una fila de movimientos para eliminar.", error=True)
            page.update()
            return
        ok, msg = store.delete_movement(selected_movement_id)
        set_status(msg, error=not ok)
        if ok:
            clear_stock_cache()
            selected_movement_id = None
            refresh_tables()
        page.update()

    sidebar = ft.Container(
        width=72,
        gradient=ft.LinearGradient(
            begin=ft.Alignment(0, -1),
            end=ft.Alignment(0, 1),
            colors=[ft.Colors.BLUE_900, ft.Colors.INDIGO_800],
        ),
        padding=10,
        content=ft.Column(
            [
                ft.Icon(ft.Icons.WIDGETS, color=ft.Colors.WHITE, size=24),
                sidebar_nav_col,
                ft.Container(expand=True),
                ft.IconButton(icon=ft.Icons.REFRESH, tooltip="Actualizar vista", on_click=lambda e: refresh_tables(), icon_color=ft.Colors.WHITE70),
                ft.IconButton(icon=ft.Icons.LOGOUT, tooltip="Salir", on_click=close_session, icon_color=ft.Colors.WHITE),
            ],
            horizontal_alignment=ft.CrossAxisAlignment.CENTER,
        ),
    )
    insumo_sidebar = ft.Container(
        visible=False,
        width=265,
        bgcolor=ft.Colors.INDIGO_700,
        padding=16,
        content=ft.Column(
            [
                sidebar_account_title,
                sidebar_account_col,
                ft.Divider(color=ft.Colors.WHITE24),
                sidebar_insumo_title,
                hide_zero_stock_cb,
                sidebar_insumo_col,
            ],
            scroll=ft.ScrollMode.AUTO,
        ),
    )

    stock_card = ft.Container(
        border_radius=16,
        bgcolor=ft.Colors.WHITE,
        shadow=card_shadow,
        border=ft.Border.all(1, ft.Colors.BLUE_100),
        padding=18,
        content=ft.Row(
            [
                ft.Column(
                    [
                        ft.Text("Stock actual", size=16, weight=ft.FontWeight.W_600, color=ft.Colors.BLUE_GREY_700),
                        stock_value_text,
                        stock_unit_text,
                    ],
                    spacing=2,
                    expand=True,
                ),
                ft.Container(
                    width=170,
                    height=170,
                    alignment=ft.Alignment(0, 0),
                    content=ft.Stack([stock_image_fallback, stock_image]),
                ),
            ],
            alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
            vertical_alignment=ft.CrossAxisAlignment.CENTER,
        ),
    )
    movement_card = ft.Container(
        border_radius=16,
        bgcolor=ft.Colors.WHITE,
        shadow=card_shadow,
        border=ft.Border.all(1, ft.Colors.BLUE_GREY_100),
        padding=14,
        content=ft.Column(
            [
                ft.Row(
                    [
                        ft.Text("Registrar movimiento", size=20, weight=ft.FontWeight.W_700),
                        ft.Row(
                            [
                                ft.Button("Actualizar", icon=ft.Icons.REFRESH, on_click=refresh_active_from_master),
                                ft.Button("Guardar movimiento", icon=ft.Icons.SAVE, on_click=save_movement),
                            ],
                            spacing=8,
                        ),
                    ],
                    alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                ),
                ft.ResponsiveRow(
                    [
                        ft.Container(tipo_dd, col={"sm": 6, "md": 4, "xl": 3}),
                        ft.Container(cantidad_tf, col={"sm": 6, "md": 4, "xl": 3}),
                        ft.Container(unidad_dd, col={"sm": 6, "md": 4, "xl": 2}),
                    ],
                    spacing=8,
                    run_spacing=8,
                ),
                ft.ResponsiveRow(
                    [
                        ft.Container(responsable_dd, col={"sm": 6, "md": 4, "xl": 3}),
                        ft.Container(obs_dd, col={"sm": 6, "md": 4, "xl": 3}),
                        ft.Container(obs_detail_tf, col={"sm": 12, "md": 4, "xl": 4}),
                    ],
                    spacing=8,
                    run_spacing=8,
                ),
            ],
            spacing=10,
        ),
    )

    delete_card = ft.Container(
        border_radius=16,
        bgcolor=ft.Colors.WHITE,
        shadow=card_shadow,
        border=ft.Border.all(1, ft.Colors.BLUE_GREY_100),
        padding=14,
        content=ft.Column(
            [
                ft.Text("Eliminar movimiento", size=18, weight=ft.FontWeight.W_600),
                ft.Row(
                    [
                        ft.Container(delete_id_dd, width=320),
                        ft.Button("Eliminar seleccionado", icon=ft.Icons.DELETE, on_click=delete_selected),
                        selected_id_text,
                    ],
                    spacing=10,
                    wrap=True,
                ),
            ],
            spacing=8,
        ),
    )
    history_card = ft.Container(
        border_radius=16,
        bgcolor=ft.Colors.WHITE,
        shadow=card_shadow,
        padding=18,
        border=ft.Border.all(1, ft.Colors.GREY_300),
        content=ft.Column(
            [
                ft.Text("Historial reciente", size=20, weight=ft.FontWeight.W_600),
                ft.Container(content=ft.Column([mov_table], scroll=ft.ScrollMode.AUTO), height=190),
            ]
        ),
    )

    work_panel = ft.Column(
        visible=False,
        controls=[stock_card, movement_card, delete_card, history_card],
        spacing=16,
    )

    summary_panel = ft.Column(
        visible=False,
        spacing=14,
        controls=[
            ft.Container(
                border_radius=16,
                bgcolor=ft.Colors.WHITE,
                shadow=card_shadow,
                border=ft.Border.all(1, ft.Colors.BLUE_GREY_100),
                padding=18,
                content=ft.Column(
                    [
                        ft.Text("Resumen de stock por cuenta", size=22, weight=ft.FontWeight.W_700),
                        ft.Text("Selecciona una cuenta para ver el stock actual de cada insumo.", color=ft.Colors.BLUE_GREY_600),
                        summary_hide_zero_cb,
                        summary_segment_row,
                    ],
                    spacing=10,
                ),
            ),
            summary_cards,
        ],
    )

    data_panel = ft.Column(
        visible=False,
        controls=[
            ft.Container(
                border_radius=16,
                bgcolor=ft.Colors.WHITE,
                shadow=card_shadow,
                padding=18,
                border=ft.Border.all(1, ft.Colors.BLUE_GREY_100),
                content=ft.Column(
                    [
                        ft.Text("Fuente de datos", size=18, weight=ft.FontWeight.W_600),
                        ft.Row(
                            [
                                excel_path,
                                ft.Button("Cargar / Crear", icon=ft.Icons.FOLDER_OPEN, on_click=load_excel),
                                ft.Button("Importar historico", icon=ft.Icons.REFRESH, on_click=refresh_data),
                                ft.Button("Cerrar sesion / Salir", icon=ft.Icons.LOGOUT, on_click=close_session),
                            ],
                            wrap=True,
                        ),
                        status,
                    ],
                    spacing=10,
                ),
            ),
        ],
    )

    gestion_panel = ft.Column(
        visible=False,
        controls=[
            ft.Container(
                border_radius=16,
                bgcolor=ft.Colors.WHITE,
                shadow=card_shadow,
                padding=18,
                border=ft.Border.all(1, ft.Colors.BLUE_GREY_100),
                content=ft.Column(
                    [
                        ft.Text("Creacion / Eliminacion de Insumos", size=20, weight=ft.FontWeight.W_700),
                        ft.Text(
                            "Crea automaticamente el Kardex (ruta de suministros) y la DB de movimientos (app). "
                            "Puedes seleccionar una o varias cuentas para el stock inicial.",
                            color=ft.Colors.BLUE_GREY_600,
                        ),
                        ft.ResponsiveRow(
                            [
                                ft.Container(manage_insumo_name_tf, col={"sm": 12, "md": 6, "xl": 5}),
                                ft.Container(manage_initial_stock_tf, col={"sm": 12, "md": 3, "xl": 2}),
                                ft.Container(
                                    ft.Row(
                                        [manage_stock_all_cb, manage_stock_kcc_cb, manage_stock_col_cb, manage_stock_sin_cb],
                                        wrap=True,
                                        spacing=10,
                                    ),
                                    col={"sm": 12, "md": 9, "xl": 7},
                                ),
                                ft.Container(
                                    ft.Button("Crear insumo", icon=ft.Icons.ADD_BOX, on_click=on_create_insumo),
                                    col={"sm": 12, "md": 3, "xl": 2},
                                ),
                            ],
                            spacing=10,
                            run_spacing=10,
                        ),
                        ft.Divider(height=18),
                        ft.ResponsiveRow(
                            [
                                ft.Container(manage_delete_insumo_dd, col={"sm": 12, "md": 6, "xl": 5}),
                                ft.Container(
                                    ft.Button("Eliminar insumo", icon=ft.Icons.DELETE_FOREVER, on_click=on_delete_insumo),
                                    col={"sm": 12, "md": 3, "xl": 2},
                                ),
                            ],
                            spacing=10,
                            run_spacing=10,
                        ),
                    ],
                    spacing=10,
                ),
            )
        ],
    )

    dashboard_panel = ft.Column(
        visible=False,
        controls=[
            ft.Container(
                border_radius=16,
                bgcolor=ft.Colors.WHITE,
                shadow=card_shadow,
                padding=18,
                border=ft.Border.all(1, ft.Colors.GREY_300),
                content=ft.Column(
                    [
                        ft.Row(
                            [
                                stock_item_filter,
                                dashboard_insumo_dd,
                                dashboard_hide_zero_cb,
                                ft.Button("Aplicar filtros", icon=ft.Icons.FILTER_ALT, on_click=apply_filters),
                                ft.Button("Marcar validado", icon=ft.Icons.CHECK_CIRCLE, on_click=mark_insumo_validated),
                                report_period_dd,
                            ]
                        ),
                        report_text,
                    ],
                    spacing=10,
                ),
            )
        ],
    )

    right_panel = ft.Container(
        expand=True,
        padding=20,
        bgcolor=ft.Colors.BLUE_GREY_50,
        content=ft.Column(
            [
                blank_panel,
                summary_panel,
                data_panel,
                gestion_panel,
                dashboard_panel,
                work_panel,
            ],
            scroll=ft.ScrollMode.AUTO,
        ),
    )

    right_panel.content = ft.Column(
        [
            blank_panel,
            summary_panel,
            data_panel,
            gestion_panel,
            dashboard_panel,
            work_panel,
        ],
        scroll=ft.ScrollMode.AUTO,
    )

    page.overlay.append(action_modal_layer)
    page.overlay.append(loading_layer)

    load_disk_stock_cache()
    load_ui_state()

    page.add(
        ft.Row(
            [sidebar, insumo_sidebar, right_panel],
            expand=True,
            spacing=0,
            vertical_alignment=ft.CrossAxisAlignment.STRETCH,
        )
    )
    refresh_catalog_controls()
    refresh_sidebar()
    update_insumo_options()
    update_obs_detail_state()
    refresh_visibility()
    refresh_tables()


if __name__ == "__main__":
    ft.run(main)
