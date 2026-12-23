"""
Equivalence Partitioning (Классы эквивалентности) + Boundary Value Analysis (Граничные значения).
Matches the classic QA table format:
  Название класса | Границы класса | Тестовые данные внутри класса | Тестовые значения на границах
plus Valid/Invalid classification, Expected Result, and automatic 2-point / 3-point BVA calculation.
"""

from __future__ import annotations

import csv
import html as html_lib
import re
import uuid
from dataclasses import dataclass
from pathlib import Path
from typing import Any


def _new_id(prefix: str = "ep") -> str:
    return f"{prefix}_{uuid.uuid4().hex[:8]}"


def _fmt_num(val: float) -> str:
    if abs(val - round(val)) < 1e-9:
        return str(int(round(val)))
    return f"{val:.4f}".rstrip("0").rstrip(".")


def parse_numbers(text: str) -> list[float]:
    """Extracts numeric boundary values from strings like '3, 20', '3..20', '21', '0'."""
    if not text:
        return []
    cleaned = text.replace("..", ",").replace("–", ",").replace("—", ",").replace(";", ",")
    matches = re.findall(r"-?\d+(?:[.,]\d+)?", cleaned)
    nums: list[float] = []
    for m in matches:
        try:
            nums.append(float(m.replace(",", ".")))
        except ValueError:
            pass
    return nums


def calculate_bva(
    boundaries_str: str,
    mode: str = "3-point",
    step: float = 1.0,
) -> tuple[str, str]:
    """
    Given a boundary string (e.g. '3, 20' or '21' or '0'), returns:
      (inside_value_str, boundary_values_str)
    following 3-point (b-step, b, b+step) or 2-point BVA theory.
    """
    nums = parse_numbers(boundaries_str)
    if not nums:
        return "", ""

    if len(nums) == 1:
        b = nums[0]
        if abs(b) < 1e-9:
            return "0", "0"
        if mode == "2-point":
            pts = [b - step, b] if b < 0 else [b - step, b, b + step]
        else:
            pts = [b - step, b, b + step]
        pts = sorted(set(pts))
        inside = b + step * 5 if b > 0 else b - step * 5
        return _fmt_num(inside), ", ".join(_fmt_num(p) for p in pts)

    lo, hi = min(nums[0], nums[1]), max(nums[0], nums[1])
    mid = (lo + hi) / 2.0
    if abs(step - 1.0) < 1e-9 and abs(lo - round(lo)) < 1e-9 and abs(hi - round(hi)) < 1e-9:
        mid = float(int((lo + hi) // 2))

    if mode == "2-point":
        pts = [lo - step, lo, hi, hi + step]
    else:
        pts = [lo - step, lo, lo + step, hi - step, hi, hi + step]

    # Deduplicate while preserving order
    unique_pts: list[float] = []
    for p in sorted(pts):
        if not any(abs(p - u) < 1e-9 for u in unique_pts):
            unique_pts.append(p)

    return _fmt_num(mid), ", ".join(_fmt_num(p) for p in unique_pts)


@dataclass
class EPBVARow:
    id: str
    class_name: str
    boundaries: str
    inside_values: str
    boundary_values: str
    is_valid: bool = True
    expected_result: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "class_name": self.class_name,
            "boundaries": self.boundaries,
            "inside_values": self.inside_values,
            "boundary_values": self.boundary_values,
            "is_valid": bool(self.is_valid),
            "expected_result": self.expected_result,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "EPBVARow":
        return cls(
            id=str(data.get("id") or _new_id()),
            class_name=str(data.get("class_name", "")),
            boundaries=str(data.get("boundaries", "")),
            inside_values=str(data.get("inside_values", "")),
            boundary_values=str(data.get("boundary_values", "")),
            is_valid=bool(data.get("is_valid", True)),
            expected_result=str(data.get("expected_result", "")),
        )


class EPBVATable:
    """Equivalence Partitioning + Boundary Value Analysis table."""

    tab_type = "ep_bva"

    def __init__(
        self,
        title: str = "Классы эквивалентности и граничные значения",
        description: str = "",
        bva_mode: str = "3-point",
        rows: list[EPBVARow] | None = None,
    ) -> None:
        self.title = title
        self.description = description
        self.bva_mode = bva_mode  # "3-point" | "2-point"
        self.rows: list[EPBVARow] = rows if rows is not None else []

    def add_row(
        self,
        class_name: str,
        boundaries: str = "",
        inside_values: str = "",
        boundary_values: str = "",
        is_valid: bool = True,
        expected_result: str = "",
    ) -> EPBVARow:
        row = EPBVARow(
            id=_new_id(),
            class_name=class_name.strip(),
            boundaries=str(boundaries).strip(),
            inside_values=str(inside_values).strip(),
            boundary_values=str(boundary_values).strip(),
            is_valid=is_valid,
            expected_result=expected_result.strip(),
        )
        self.rows.append(row)
        return row

    def remove_row(self, idx: int) -> bool:
        if 0 <= idx < len(self.rows):
            self.rows.pop(idx)
            return True
        return False

    def move_row(self, idx: int, delta: int) -> bool:
        new_idx = idx + delta
        if 0 <= idx < len(self.rows) and 0 <= new_idx < len(self.rows):
            self.rows[idx], self.rows[new_idx] = self.rows[new_idx], self.rows[idx]
            return True
        return False

    def generate_from_range(
        self,
        field_name: str,
        min_val: float,
        max_val: float,
        step: float = 1.0,
        include_zero: bool = True,
        mode: str = "3-point",
    ) -> None:
        """Auto-generates valid and invalid EP classes + BVA values for a numeric range [min_val, max_val]."""
        self.bva_mode = mode
        lo, hi = min(min_val, max_val), max(min_val, max_val)
        f_lo, f_hi = _fmt_num(lo), _fmt_num(hi)

        # 1. Valid class
        valid_inside, valid_bva = calculate_bva(f"{f_lo}, {f_hi}", mode=mode, step=step)
        self.rows = [
            EPBVARow(
                id=_new_id(),
                class_name=f"Валидный диапазон ({field_name}) от {f_lo} до {f_hi}",
                boundaries=f"{f_lo}, {f_hi}",
                inside_values=valid_inside,
                boundary_values=valid_bva,
                is_valid=True,
                expected_result="Значение принято",
            )
        ]

        # 2. Invalid below minimum
        below_b = lo - step
        if include_zero and lo > step:
            below_inside = _fmt_num(max(step, (step + below_b) / 2.0) if below_b > step else step)
            if abs(step - 1.0) < 1e-9 and below_b >= 1:
                below_inside = _fmt_num(max(1.0, below_b - 1.0))
            below_pts = (
                [below_b - step, below_b, lo] if mode == "3-point" else [below_b, lo]
            )
            below_pts = [p for p in below_pts if p >= 0]
            self.rows.append(
                EPBVARow(
                    id=_new_id(),
                    class_name=f"Невалидный диапазон ниже минимума (от {_fmt_num(step)} до {f_lo})",
                    boundaries=_fmt_num(below_b),
                    inside_values=below_inside,
                    boundary_values=", ".join(_fmt_num(p) for p in sorted(set(below_pts))),
                    is_valid=False,
                    expected_result="Ошибка: значение меньше минимального",
                )
            )
        else:
            below_inside = _fmt_num(below_b - step * 5)
            below_pts = [below_b - step, below_b, lo] if mode == "3-point" else [below_b, lo]
            self.rows.append(
                EPBVARow(
                    id=_new_id(),
                    class_name=f"Невалидный диапазон: менее {f_lo}",
                    boundaries=_fmt_num(below_b),
                    inside_values=below_inside,
                    boundary_values=", ".join(_fmt_num(p) for p in sorted(set(below_pts))),
                    is_valid=False,
                    expected_result="Ошибка: значение меньше минимального",
                )
            )

        # 3. Invalid above maximum
        above_b = hi + step
        above_inside = _fmt_num(above_b + step * 9)
        above_pts = [hi, above_b, above_b + step] if mode == "3-point" else [hi, above_b]
        self.rows.append(
            EPBVARow(
                id=_new_id(),
                class_name=f"Невалидный диапазон: более {f_hi}",
                boundaries=_fmt_num(above_b),
                inside_values=above_inside,
                boundary_values=", ".join(_fmt_num(p) for p in sorted(set(above_pts))),
                is_valid=False,
                expected_result="Ошибка: значение превышает максимум",
            )
        )

        # 4. Empty / Zero class
        if include_zero:
            self.rows.append(
                EPBVARow(
                    id=_new_id(),
                    class_name="Пустое поле / 0",
                    boundaries="0",
                    inside_values="0",
                    boundary_values="0",
                    is_valid=False,
                    expected_result="Ошибка: обязательное поле",
                )
            )

    def unique_boundary_values(self) -> list[str]:
        """Returns deduplicated list of all boundary test values across classes."""
        seen: set[str] = set()
        result: list[str] = []
        for r in self.rows:
            for token in re.split(r"[,;]+", r.boundary_values):
                t = token.strip()
                if t and t not in seen:
                    seen.add(t)
                    result.append(t)
        return result

    def to_dict(self) -> dict[str, Any]:
        return {
            "tab_type": self.tab_type,
            "title": self.title,
            "description": self.description,
            "bva_mode": self.bva_mode,
            "rows": [r.to_dict() for r in self.rows],
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "EPBVATable":
        return cls(
            title=str(data.get("title", "Классы эквивалентности и граничные значения")),
            description=str(data.get("description", "")),
            bva_mode=str(data.get("bva_mode", "3-point")),
            rows=[EPBVARow.from_dict(r) for r in data.get("rows", [])],
        )

    def export_csv(self, path: str | Path) -> None:
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f, delimiter=";")
            writer.writerow([
                "Название класса",
                "Границы класса",
                "Тестовые данные внутри класса",
                "Тестовые значения на границах",
                "Тип класса",
                "Ожидаемый результат",
            ])
            for r in self.rows:
                writer.writerow([
                    r.class_name,
                    r.boundaries,
                    r.inside_values,
                    r.boundary_values,
                    "Валидный" if r.is_valid else "Невалидный",
                    r.expected_result,
                ])

    def export_markdown(self, path: str | Path) -> None:
        lines = [f"# {self.title}", ""]
        if self.description:
            lines.extend([self.description, ""])
        lines.append("| Название класса | Границы класса | Тестовые данные внутри класса | Тестовые значения на границах | Тип | Ожидаемый результат |")
        lines.append("| --- | --- | --- | --- | --- | --- |")
        for r in self.rows:
            kind = "Валидный" if r.is_valid else "Невалидный"
            lines.append(
                f"| {r.class_name} | {r.boundaries} | {r.inside_values} | {r.boundary_values} | {kind} | {r.expected_result or '—'} |"
            )
        Path(path).write_text("\n".join(lines) + "\n", encoding="utf-8")

    def export_html(self, path: str | Path) -> None:
        esc = html_lib.escape
        rows_html = []
        for r in self.rows:
            cls = "valid" if r.is_valid else "invalid"
            badge = "Валидный" if r.is_valid else "Невалидный"
            rows_html.append(
                f"<tr><td>{esc(r.class_name)}</td><td class='c'>{esc(r.boundaries)}</td>"
                f"<td class='c'>{esc(r.inside_values)}</td><td class='c'><b>{esc(r.boundary_values)}</b></td>"
                f"<td class='c {cls}'>{badge}</td><td>{esc(r.expected_result or '—')}</td></tr>"
            )
        doc = f"""<!DOCTYPE html>
<html lang="ru"><head><meta charset="utf-8"><title>{esc(self.title)}</title>
<style>
  body {{ font-family: 'Segoe UI', Arial, sans-serif; margin: 28px; color: #1e293b; background: #f8fafc; }}
  table {{ border-collapse: collapse; width: 100%; background: #fff; box-shadow: 0 1px 3px rgba(0,0,0,.06); }}
  th, td {{ border: 1px solid #cbd5e1; padding: 9px 12px; font-size: 14px; }}
  th {{ background: #1e3a5f; color: #fff; text-align: left; }}
  td.c {{ text-align: center; }}
  td.valid {{ background: #dcfce7; color: #166534; font-weight: 600; }}
  td.invalid {{ background: #fee2e2; color: #991b1b; font-weight: 600; }}
</style></head><body>
  <h1>{esc(self.title)}</h1>
  <p>{esc(self.description)}</p>
  <table>
    <thead><tr><th>Название класса</th><th>Границы класса</th><th>Тестовые данные внутри класса</th><th>Тестовые значения на границах</th><th>Тип</th><th>Ожидаемый результат</th></tr></thead>
    <tbody>{''.join(rows_html)}</tbody>
  </table>
</body></html>"""
        Path(path).write_text(doc, encoding="utf-8")


def create_ep_bva_preset(preset_key: str = "chars_3_20") -> EPBVATable:
    if preset_key == "age_18_65":
        t = EPBVATable(
            title="Возраст пользователя (18–65 лет)",
            description="Классы эквивалентности и 3-точечные граничные значения для числового поля возраста.",
            bva_mode="3-point",
        )
        t.generate_from_range("Возраст", 18, 65, step=1, include_zero=True, mode="3-point")
        return t

    # Default preset matching user's КЭ ДЗ.xlsx!
    t = EPBVATable(
        title="Длина поля: от 3 до 20 символов (КЭ + ГЗ)",
        description="Пример из практики QA: разбиение на классы эквивалентности и 3-точечный анализ граничных значений.",
        bva_mode="3-point",
    )
    t.add_row(
        "Валидное количество символов в диапазоне от 3 до 20",
        "3, 20",
        "11",
        "2, 3, 4, 19, 20, 21",
        is_valid=True,
        expected_result="Поле валидно, данные сохранены",
    )
    t.add_row(
        "Диапазон от 1 до 3 символов",
        "2",
        "1",
        "1, 2, 3",
        is_valid=False,
        expected_result="Ошибка: минимум 3 символа",
    )
    t.add_row(
        "Более 20 символов",
        "21",
        "30",
        "20, 21, 22",
        is_valid=False,
        expected_result="Ошибка: максимум 20 символов",
    )
    t.add_row(
        "Пустое поле без символов",
        "0",
        "0",
        "0",
        is_valid=False,
        expected_result="Ошибка: поле не может быть пустым",
    )
    return t
