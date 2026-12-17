# -*- coding: utf-8 -*-
"""
Repositorio SQLite local (data/tvm_history.db) para registrar, buscar,
recargar, exportar y eliminar calculos de Valor Presente, Futuro, Anualidades,
Gradientes y Tablas de Amortizacion / Capitalizacion.
"""

from __future__ import annotations

from contextlib import contextmanager
from datetime import datetime
from io import BytesIO
import json
from pathlib import Path
import sqlite3
from typing import Any, Iterator
import uuid

from PIL import Image


class TvmHistoryRepository:
    def __init__(self, base_dir: Path) -> None:
        self.base_dir = Path(base_dir)
        self.data_dir = self.base_dir / "data"
        self.data_dir.mkdir(parents=True, exist_ok=True)
        self.media_dir = self.data_dir / "media" / "ejercicios"
        self.media_dir.mkdir(parents=True, exist_ok=True)
        self.db_path = self.data_dir / "tvm_history.db"
        self._init_schema()

    @contextmanager
    def _connect(self) -> Iterator[sqlite3.Connection]:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        try:
            with conn:
                yield conn
        finally:
            conn.close()

    def _init_schema(self) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS calculations (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    created_at TEXT NOT NULL,
                    label TEXT NOT NULL,
                    module_key TEXT NOT NULL,
                    module_name TEXT NOT NULL,
                    objective TEXT NOT NULL,
                    tabla_tipo TEXT NOT NULL,
                    n_periodos REAL NOT NULL,
                    tasa_periodica REAL NOT NULL,
                    vp REAL NOT NULL,
                    vf REAL NOT NULL,
                    cuota REAL NOT NULL,
                    resultado_texto TEXT NOT NULL,
                    inputs_json TEXT NOT NULL,
                    schedule_json TEXT NOT NULL,
                    photo_rel_path TEXT NOT NULL DEFAULT ''
                )
                """
            )
            cols = {r["name"] for r in conn.execute("PRAGMA table_info(calculations)").fetchall()}
            if "photo_rel_path" not in cols:
                conn.execute("ALTER TABLE calculations ADD COLUMN photo_rel_path TEXT NOT NULL DEFAULT ''")

    # ------------------------------------------------------------------ Media (Photos)
    def save_exercise_photo(self, source_path: str | Path) -> str:
        src = Path(source_path)
        if not src.is_file():
            raise FileNotFoundError(f"No existe la imagen: {src}")
        with Image.open(src) as img:
            return self.save_exercise_pil_image(img)

    def save_exercise_pil_image(self, img: Image.Image) -> str:
        clean = img.convert("RGB") if img.mode in ("P", "LA") else img.copy()
        if clean.mode not in ("RGB", "RGBA"):
            clean = clean.convert("RGB")
        fname = f"ej_{uuid.uuid4().hex[:12]}.png"
        dest = self.media_dir / fname
        clean.save(dest, format="PNG")
        return f"media/ejercicios/{fname}"

    def resolve_media_path(self, rel_path: str | None) -> Path | None:
        if not rel_path:
            return None
        p = self.data_dir / rel_path
        return p if p.is_file() else None

    def save_calculation(
        self,
        *,
        label: str,
        module_key: str,
        module_name: str,
        objective: str,
        tabla_tipo: str,
        n_periodos: float,
        tasa_periodica: float,
        vp: float,
        vf: float,
        cuota: float,
        resultado_texto: str,
        inputs: dict[str, Any],
        schedule: list[dict[str, Any]],
        photo_rel_path: str = "",
    ) -> int:
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        clean_label = label.strip() or f"{module_name} ({ts})"
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO calculations (
                    created_at, label, module_key, module_name, objective, tabla_tipo,
                    n_periodos, tasa_periodica, vp, vf, cuota, resultado_texto,
                    inputs_json, schedule_json, photo_rel_path
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    ts,
                    clean_label,
                    module_key,
                    module_name,
                    objective,
                    tabla_tipo,
                    float(n_periodos),
                    float(tasa_periodica),
                    float(vp),
                    float(vf),
                    float(cuota),
                    resultado_texto,
                    json.dumps(inputs, ensure_ascii=False),
                    json.dumps(schedule, ensure_ascii=False),
                    str(photo_rel_path or ""),
                ),
            )
            return int(cur.lastrowid)

    def update_calculation_photo(self, calc_id: int, photo_rel_path: str) -> None:
        with self._connect() as conn:
            conn.execute(
                "UPDATE calculations SET photo_rel_path = ? WHERE id = ?",
                (str(photo_rel_path or ""), int(calc_id)),
            )

    def list_calculations(self, module_filter: str | None = None, search: str = "") -> list[dict[str, Any]]:
        sql = "SELECT * FROM calculations WHERE 1=1"
        params: list[Any] = []
        if module_filter and module_filter != "Todos":
            sql += " AND module_name = ?"
            params.append(module_filter)
        q = search.strip().lower()
        if q:
            sql += " AND (LOWER(label) LIKE ? OR LOWER(module_name) LIKE ? OR LOWER(objective) LIKE ?)"
            like = f"%{q}%"
            params.extend([like, like, like])
        sql += " ORDER BY id DESC"

        with self._connect() as conn:
            rows = conn.execute(sql, params).fetchall()
            out: list[dict[str, Any]] = []
            for r in rows:
                d = dict(r)
                d["inputs"] = json.loads(d.pop("inputs_json"))
                d["schedule"] = json.loads(d.pop("schedule_json"))
                out.append(d)
            return out

    def get_calculation(self, calc_id: int) -> dict[str, Any] | None:
        with self._connect() as conn:
            r = conn.execute("SELECT * FROM calculations WHERE id = ?", (int(calc_id),)).fetchone()
            if not r:
                return None
            d = dict(r)
            d["inputs"] = json.loads(d.pop("inputs_json"))
            d["schedule"] = json.loads(d.pop("schedule_json"))
            return d

    def delete_calculation(self, calc_id: int) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM calculations WHERE id = ?", (int(calc_id),))

    def export_history_excel(self, out_path: str | Path) -> Path:
        from openpyxl import Workbook
        from openpyxl.drawing.image import Image as XLImage
        from openpyxl.styles import Alignment, Font, PatternFill

        rows = self.list_calculations()
        wb = Workbook()
        ws = wb.active
        ws.title = "HISTORIAL_CALCULOS"

        hdr_fill = PatternFill("solid", fgColor="1F4E79")
        hdr_font = Font(color="FFFFFF", bold=True)
        money_fmt = "$#,##0.00"
        pct_fmt = "0.0000%"

        headers = ["ID", "Fecha", "Etiqueta / Proyecto", "Módulo", "Objetivo", "Tabla", "N° Períodos", "Tasa Per.", "VP / P", "VF / F", "Cuota / A1", "Resultado", "Foto Ejercicio"]
        ws.append(headers)
        for c in range(1, len(headers) + 1):
            cell = ws.cell(1, c)
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center")

        for r in rows:
            p_path = self.resolve_media_path(r.get("photo_rel_path"))
            ws.append([
                r["id"],
                r["created_at"],
                r["label"],
                r["module_name"],
                r["objective"],
                r["tabla_tipo"],
                r["n_periodos"],
                r["tasa_periodica"],
                r["vp"],
                r["vf"],
                r["cuota"],
                r["resultado_texto"],
                "" if p_path else "Sin foto",
            ])
            ri = ws.max_row
            ws.cell(ri, 7).number_format = "0.00"
            ws.cell(ri, 8).number_format = pct_fmt
            for mc in (9, 10, 11):
                ws.cell(ri, mc).number_format = money_fmt
            if p_path:
                try:
                    with Image.open(p_path) as im:
                        thumb = im.convert("RGB")
                        thumb.thumbnail((110, 75))
                        buf = BytesIO()
                        thumb.save(buf, format="PNG")
                        buf.seek(0)
                        xl_img = XLImage(buf)
                        xl_img.width, xl_img.height = thumb.size
                        ws.add_image(xl_img, f"M{ri}")
                        ws.row_dimensions[ri].height = 60
                except Exception:
                    ws.cell(ri, 13, "Error imagen")

        for col in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(44, max(12, max_len + 3))
        ws.column_dimensions["M"].width = 18

        out = Path(out_path)
        wb.save(out)
        return out
