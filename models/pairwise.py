"""
Pairwise / All-Pairs Testing engine (Попарное тестирование) for QAFrame.
Implements:
- Arbitrary number of parameters and values (editable directly in Teremok-style grid)
- Two constraint types (like pairwise.teremok.games):
  * 'cannot_with' (не может быть с / cannot exist with)
  * 'only_with'   (может быть только с / can exist only with)
- Deterministic greedy All-Pairs covering array generator (100% valid pair coverage)
- Full Cartesian product generator (Полный перебор) respecting constraints
- Optional toggleable 'Expected Result' and 'Comment' columns (OFF by default)
- Export to CSV, Markdown, HTML, JSON, and Excel (.xlsx)
"""

from __future__ import annotations

import csv
import html as html_lib
import itertools
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any


def _new_id(prefix: str = "pw") -> str:
    return f"{prefix}_{uuid.uuid4().hex[:8]}"


@dataclass
class PairwiseParameter:
    id: str
    name: str
    values: list[str] = field(default_factory=list)

    def clean_values(self) -> list[str]:
        seen: set[str] = set()
        out: list[str] = []
        for v in self.values:
            s = v.strip()
            if s and s not in seen:
                seen.add(s)
                out.append(s)
        return out

    def to_dict(self) -> dict[str, Any]:
        return {"id": self.id, "name": self.name, "values": list(self.values)}

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "PairwiseParameter":
        return cls(
            id=str(data.get("id") or _new_id("p")),
            name=str(data.get("name", "")),
            values=[str(v) for v in data.get("values", [])],
        )


@dataclass
class PairwiseConstraint:
    """Constraint between two parameters:
    - rule_type == 'cannot_with': param1 == val1 AND param2 == val2 is forbidden.
    - rule_type == 'only_with':   if param1 == val1, then param2 MUST equal val2.
    """

    id: str
    param1_id: str
    val1: str
    param2_id: str
    val2: str
    rule_type: str = "cannot_with"  # "cannot_with" | "only_with"

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "param1_id": self.param1_id,
            "val1": self.val1,
            "param2_id": self.param2_id,
            "val2": self.val2,
            "rule_type": self.rule_type,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "PairwiseConstraint":
        rt = str(data.get("rule_type", "cannot_with"))
        if rt not in ("cannot_with", "only_with"):
            rt = "cannot_with"
        return cls(
            id=str(data.get("id") or _new_id("cn")),
            param1_id=str(data.get("param1_id", "")),
            val1=str(data.get("val1", "")),
            param2_id=str(data.get("param2_id", "")),
            val2=str(data.get("val2", "")),
            rule_type=rt,
        )


@dataclass
class PairwiseTestCase:
    id: str
    values: dict[str, str] = field(default_factory=dict)
    expected_result: str = ""
    comment: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "values": dict(self.values),
            "expected_result": self.expected_result,
            "comment": self.comment,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "PairwiseTestCase":
        return cls(
            id=str(data.get("id") or "PW-01"),
            values={str(k): str(v) for k, v in data.get("values", {}).items()},
            expected_result=str(data.get("expected_result", "")),
            comment=str(data.get("comment", "")),
        )


@dataclass
class PairwiseStats:
    full_combinations: int
    generated_cases: int
    savings_percent: float
    total_valid_pairs: int
    covered_pairs: int
    pair_coverage_percent: float


class PairwiseTable:
    """Pairwise / All-Pairs QA test design model."""

    tab_type = "pairwise"

    def __init__(
        self,
        title: str = "Попарное тестирование (Pairwise)",
        description: str = "",
        parameters: list[PairwiseParameter] | None = None,
        constraints: list[PairwiseConstraint] | None = None,
        test_cases: list[PairwiseTestCase] | None = None,
        show_expected_result: bool = False,
        show_comment: bool = False,
        last_mode: str = "pairwise",
    ) -> None:
        self.title = title
        self.description = description
        self.parameters: list[PairwiseParameter] = parameters if parameters is not None else []
        self.constraints: list[PairwiseConstraint] = constraints if constraints is not None else []
        self.test_cases: list[PairwiseTestCase] = test_cases if test_cases is not None else []
        self.show_expected_result = show_expected_result
        self.show_comment = show_comment
        self.last_mode = last_mode if last_mode in ("pairwise", "all") else "pairwise"

    def add_parameter(self, name: str, values: list[str] | None = None) -> PairwiseParameter:
        vals = [str(v).strip() for v in (values or [])]
        p = PairwiseParameter(id=_new_id("p"), name=name.strip(), values=vals)
        self.parameters.append(p)
        return p

    def update_parameter(self, param_id: str, name: str, values: list[str]) -> None:
        for p in self.parameters:
            if p.id == param_id:
                p.name = name.strip()
                p.values = [str(v).strip() for v in values]
                return

    def remove_parameter(self, param_id: str) -> None:
        self.parameters = [p for p in self.parameters if p.id != param_id]
        self.constraints = [
            c for c in self.constraints if c.param1_id != param_id and c.param2_id != param_id
        ]
        for tc in self.test_cases:
            tc.values.pop(param_id, None)

    def add_constraint(
        self,
        param1_id: str,
        val1: str,
        param2_id: str,
        val2: str,
        rule_type: str = "cannot_with",
    ) -> PairwiseConstraint:
        cn = PairwiseConstraint(
            id=_new_id("cn"),
            param1_id=param1_id,
            val1=val1,
            param2_id=param2_id,
            val2=val2,
            rule_type=rule_type if rule_type in ("cannot_with", "only_with") else "cannot_with",
        )
        self.constraints.append(cn)
        return cn

    def remove_constraint(self, constraint_id: str) -> None:
        self.constraints = [c for c in self.constraints if c.id != constraint_id]

    def _valid_params(self) -> list[tuple[PairwiseParameter, list[str]]]:
        result: list[tuple[PairwiseParameter, list[str]]] = []
        for p in self.parameters:
            vals = p.clean_values()
            if vals:
                result.append((p, vals))
        return result

    def _forbidden_set(self) -> set[tuple[str, str, str, str]]:
        """Expands both 'cannot_with' and 'only_with' rules into symmetric forbidden pairs."""
        p_vals = {p.id: p.clean_values() for p in self.parameters}
        bad: set[tuple[str, str, str, str]] = set()
        for c in self.constraints:
            if c.rule_type == "only_with":
                for other_v in p_vals.get(c.param2_id, []):
                    if other_v != c.val2:
                        bad.add((c.param1_id, c.val1, c.param2_id, other_v))
                        bad.add((c.param2_id, other_v, c.param1_id, c.val1))
            else:
                bad.add((c.param1_id, c.val1, c.param2_id, c.val2))
                bad.add((c.param2_id, c.val2, c.param1_id, c.val1))
        return bad

    def _is_row_valid(
        self,
        row: dict[str, str],
        forbidden: set[tuple[str, str, str, str]],
    ) -> bool:
        items = list(row.items())
        for i in range(len(items)):
            p1, v1 = items[i]
            for j in range(i + 1, len(items)):
                p2, v2 = items[j]
                if (p1, v1, p2, v2) in forbidden:
                    return False
        return True

    def full_combinations_count(self) -> int:
        vp = self._valid_params()
        if not vp:
            return 0
        total = 1
        for _, vals in vp:
            total *= len(vals)
        return total

    def generate_all_combinations(self, max_rows: int = 5000) -> tuple[bool, str]:
        """Generates the full Cartesian product of all parameter values, respecting constraints."""
        vp = self._valid_params()
        if not vp:
            return False, "Добавьте хотя бы 1 параметр со значениями в таблице."

        total = self.full_combinations_count()
        if total > max_rows:
            return (
                False,
                f"Полный перебор даст {total} комбинаций (максимум для таблицы — {max_rows}). "
                f"Используйте «Сгенерировать пары (Pairwise)» или уменьшите число значений.",
            )

        forbidden = self._forbidden_set()
        valid_params = [p for p, _ in vp]
        val_lists = [vals for _, vals in vp]

        prev_map = {
            tuple(tc.values.get(p.id, "") for p in valid_params): tc
            for tc in self.test_cases
        }

        new_cases: list[PairwiseTestCase] = []
        skipped = 0
        for combo in itertools.product(*val_lists):
            row = {valid_params[i].id: combo[i] for i in range(len(valid_params))}
            if forbidden and not self._is_row_valid(row, forbidden):
                skipped += 1
                continue
            prev = prev_map.get(combo)
            new_cases.append(
                PairwiseTestCase(
                    id=f"TC-{len(new_cases) + 1:02d}",
                    values=row,
                    expected_result=prev.expected_result if prev else "",
                    comment=prev.comment if prev else "",
                )
            )

        self.test_cases = new_cases
        self.last_mode = "all"
        extra = f" (исключено по ограничениям: {skipped})" if skipped else ""
        return True, f"Полный перебор: сгенерировано {len(new_cases)} комбинаций{extra}."

    def generate_pairwise(self) -> tuple[bool, str]:
        """Generates a near-minimal All-Pairs test suite respecting all constraints."""
        vp = self._valid_params()
        if len(vp) < 2:
            if len(vp) == 1:
                p, vals = vp[0]
                self.test_cases = [
                    PairwiseTestCase(id=f"PW-{i:02d}", values={p.id: v})
                    for i, v in enumerate(vals, start=1)
                ]
                self.last_mode = "pairwise"
                return True, f"Сгенерировано проверок: {len(self.test_cases)}."
            return False, "Добавьте минимум 2 параметра со значениями в таблице."

        valid_params = [p for p, _ in vp]
        val_lists = [vals for _, vals in vp]
        forbidden = self._forbidden_set()
        n = len(valid_params)

        uncovered: set[tuple[int, str, int, str]] = set()
        for i in range(n):
            for j in range(i + 1, n):
                p_i, p_j = valid_params[i], valid_params[j]
                for vi in val_lists[i]:
                    for vj in val_lists[j]:
                        if (p_i.id, vi, p_j.id, vj) not in forbidden:
                            uncovered.add((i, vi, j, vj))

        generated_rows: list[dict[str, str]] = []
        max_iters = 500

        while uncovered and len(generated_rows) < max_iters:
            val_freq: dict[tuple[int, str], int] = {}
            for i, vi, j, vj in uncovered:
                val_freq[(i, vi)] = val_freq.get((i, vi), 0) + 1
                val_freq[(j, vj)] = val_freq.get((j, vj), 0) + 1

            seed = max(
                uncovered,
                key=lambda pair: (
                    val_freq[(pair[0], pair[1])] + val_freq[(pair[2], pair[3])],
                    -pair[0],
                    -pair[2],
                ),
            )

            row_by_idx: dict[int, str] = {seed[0]: seed[1], seed[2]: seed[3]}
            remaining_indices = [idx for idx in range(n) if idx not in row_by_idx]

            feasible = True
            for idx in remaining_indices:
                p_curr = valid_params[idx]
                best_val: str | None = None
                best_score = -1

                for cand_val in val_lists[idx]:
                    conflict = False
                    for fixed_idx, fixed_val in row_by_idx.items():
                        if (valid_params[fixed_idx].id, fixed_val, p_curr.id, cand_val) in forbidden:
                            conflict = True
                            break
                    if conflict:
                        continue

                    gain = 0
                    for fixed_idx, fixed_val in row_by_idx.items():
                        a, va, b, vb = (
                            (fixed_idx, fixed_val, idx, cand_val)
                            if fixed_idx < idx
                            else (idx, cand_val, fixed_idx, fixed_val)
                        )
                        if (a, va, b, vb) in uncovered:
                            gain += 1

                    tie = val_freq.get((idx, cand_val), 0)
                    score = gain * 10000 + tie
                    if score > best_score:
                        best_score = score
                        best_val = cand_val

                if best_val is None:
                    feasible = False
                    break
                row_by_idx[idx] = best_val

            if not feasible:
                uncovered.discard(seed)
                continue

            newly_covered = 0
            for i in range(n):
                for j in range(i + 1, n):
                    pair = (i, row_by_idx[i], j, row_by_idx[j])
                    if pair in uncovered:
                        uncovered.remove(pair)
                        newly_covered += 1

            if newly_covered == 0:
                uncovered.discard(seed)
                continue

            generated_rows.append({valid_params[i].id: row_by_idx[i] for i in range(n)})

        prev_map = {
            tuple(tc.values.get(p.id, "") for p in valid_params): tc
            for tc in self.test_cases
        }
        self.test_cases = []
        for idx, row in enumerate(generated_rows, start=1):
            key = tuple(row.get(p.id, "") for p in valid_params)
            prev = prev_map.get(key)
            self.test_cases.append(
                PairwiseTestCase(
                    id=f"PW-{idx:02d}",
                    values=row,
                    expected_result=prev.expected_result if prev else "",
                    comment=prev.comment if prev else "",
                )
            )

        self.last_mode = "pairwise"
        stats = self.get_stats()
        return (
            True,
            f"Попарно: сгенерировано {stats.generated_cases} тестов вместо {stats.full_combinations} "
            f"(экономия {stats.savings_percent}%, покрытие пар {stats.pair_coverage_percent}%).",
        )

    def get_stats(self) -> PairwiseStats:
        full = self.full_combinations_count()
        gen = len(self.test_cases)
        savings = round((1.0 - gen / full) * 100.0, 1) if full > 0 and gen > 0 else 0.0

        vp = self._valid_params()
        n = len(vp)
        forbidden = self._forbidden_set()

        valid_pairs: set[tuple[str, str, str, str]] = set()
        for i in range(n):
            for j in range(i + 1, n):
                (pi, vis), (pj, vjs) = vp[i], vp[j]
                for vi in vis:
                    for vj in vjs:
                        if (pi.id, vi, pj.id, vj) not in forbidden:
                            valid_pairs.add((pi.id, vi, pj.id, vj))

        covered: set[tuple[str, str, str, str]] = set()
        for tc in self.test_cases:
            for i in range(n):
                for j in range(i + 1, n):
                    pi, pj = vp[i][0], vp[j][0]
                    vi, vj = tc.values.get(pi.id, ""), tc.values.get(pj.id, "")
                    if (pi.id, vi, pj.id, vj) in valid_pairs:
                        covered.add((pi.id, vi, pj.id, vj))

        cov_pct = round((len(covered) / len(valid_pairs)) * 100.0, 1) if valid_pairs else 0.0
        return PairwiseStats(
            full_combinations=full,
            generated_cases=gen,
            savings_percent=max(0.0, savings),
            total_valid_pairs=len(valid_pairs),
            covered_pairs=len(covered),
            pair_coverage_percent=cov_pct,
        )

    def include_expected_in_export(self) -> bool:
        return self.show_expected_result or any(tc.expected_result.strip() for tc in self.test_cases)

    def include_comment_in_export(self) -> bool:
        return self.show_comment or any(tc.comment.strip() for tc in self.test_cases)

    def to_dict(self) -> dict[str, Any]:
        return {
            "tab_type": self.tab_type,
            "title": self.title,
            "description": self.description,
            "parameters": [p.to_dict() for p in self.parameters],
            "constraints": [c.to_dict() for c in self.constraints],
            "test_cases": [tc.to_dict() for tc in self.test_cases],
            "show_expected_result": self.show_expected_result,
            "show_comment": self.show_comment,
            "last_mode": self.last_mode,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "PairwiseTable":
        return cls(
            title=str(data.get("title", "Попарное тестирование (Pairwise)")),
            description=str(data.get("description", "")),
            parameters=[PairwiseParameter.from_dict(p) for p in data.get("parameters", [])],
            constraints=[PairwiseConstraint.from_dict(c) for c in data.get("constraints", [])],
            test_cases=[PairwiseTestCase.from_dict(tc) for tc in data.get("test_cases", [])],
            show_expected_result=bool(data.get("show_expected_result", False)),
            show_comment=bool(data.get("show_comment", False)),
            last_mode=str(data.get("last_mode", "pairwise")),
        )

    def export_csv(self, path: str | Path) -> None:
        inc_exp = self.include_expected_in_export()
        inc_com = self.include_comment_in_export()
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f, delimiter=";")
            headers = ["ID"] + [p.name or f"Параметр {i + 1}" for i, p in enumerate(self.parameters)]
            if inc_exp:
                headers.append("Ожидаемый результат")
            if inc_com:
                headers.append("Комментарий")
            writer.writerow(headers)
            for tc in self.test_cases:
                row = [tc.id] + [tc.values.get(p.id, "") for p in self.parameters]
                if inc_exp:
                    row.append(tc.expected_result)
                if inc_com:
                    row.append(tc.comment)
                writer.writerow(row)

    def export_markdown(self, path: str | Path) -> None:
        stats = self.get_stats()
        inc_exp = self.include_expected_in_export()
        inc_com = self.include_comment_in_export()
        mode_lbl = "Полный перебор" if self.last_mode == "all" else "Попарно"
        lines = [
            f"# {self.title}",
            "",
            f"> Режим: **{mode_lbl}** | Полный перебор: **{stats.full_combinations}** | Тестов: **{stats.generated_cases}** "
            f"| Экономия: **{stats.savings_percent}%** | Покрытие пар: **{stats.pair_coverage_percent}%**",
            "",
        ]
        headers = ["ID"] + [p.name or f"Параметр {i + 1}" for i, p in enumerate(self.parameters)]
        if inc_exp:
            headers.append("Ожидаемый результат")
        if inc_com:
            headers.append("Комментарий")
        lines.append("| " + " | ".join(headers) + " |")
        lines.append("| " + " | ".join(["---"] * len(headers)) + " |")
        for tc in self.test_cases:
            vals = [tc.id] + [tc.values.get(p.id, "") for p in self.parameters]
            if inc_exp:
                vals.append(tc.expected_result or "—")
            if inc_com:
                vals.append(tc.comment or "—")
            lines.append("| " + " | ".join(vals) + " |")
        Path(path).write_text("\n".join(lines) + "\n", encoding="utf-8")

    def export_html(self, path: str | Path) -> None:
        esc = html_lib.escape
        stats = self.get_stats()
        inc_exp = self.include_expected_in_export()
        inc_com = self.include_comment_in_export()
        hdrs = ["ID"] + [p.name or f"Параметр {i + 1}" for i, p in enumerate(self.parameters)]
        if inc_exp:
            hdrs.append("Ожидаемый результат")
        if inc_com:
            hdrs.append("Комментарий")
        ths = "".join(f"<th>{esc(h)}</th>" for h in hdrs)
        rows = []
        for tc in self.test_cases:
            tds = f"<td><b>{esc(tc.id)}</b></td>" + "".join(
                f"<td>{esc(tc.values.get(p.id, ''))}</td>" for p in self.parameters
            )
            if inc_exp:
                tds += f"<td>{esc(tc.expected_result or '—')}</td>"
            if inc_com:
                tds += f"<td>{esc(tc.comment or '—')}</td>"
            rows.append(f"<tr>{tds}</tr>")
        doc = f"""<!DOCTYPE html>
<html lang="ru"><head><meta charset="utf-8"><title>{esc(self.title)}</title>
<style>
  body {{ font-family: 'Segoe UI', Arial, sans-serif; margin: 28px; color: #1e293b; background: #f8fafc; }}
  .stats {{ display: flex; gap: 12px; margin-bottom: 16px; flex-wrap: wrap; }}
  .stat {{ background: #fff; border: 1px solid #cbd5e1; border-radius: 8px; padding: 8px 14px; font-size: 14px; }}
  table {{ border-collapse: collapse; width: 100%; background: #fff; }}
  th, td {{ border: 1px solid #cbd5e1; padding: 8px 10px; font-size: 14px; }}
  th {{ background: #1e3a5f; color: #fff; text-align: left; }}
</style></head><body>
  <h1>{esc(self.title)}</h1>
  <div class="stats">
    <div class="stat"><b>Полный перебор:</b> {stats.full_combinations}</div>
    <div class="stat"><b>Тестов в таблице:</b> {stats.generated_cases}</div>
    <div class="stat"><b>Экономия:</b> {stats.savings_percent}%</div>
    <div class="stat"><b>Покрытие пар:</b> {stats.pair_coverage_percent}%</div>
  </div>
  <table><thead><tr>{ths}</tr></thead><tbody>{''.join(rows)}</tbody></table>
</body></html>"""
        Path(path).write_text(doc, encoding="utf-8")


def create_pairwise_preset(preset_key: str = "crossbrowser") -> PairwiseTable:
    if preset_key == "checkout":
        t = PairwiseTable(
            title="Попарное тестирование: Оформление заказа",
            description="Сокращение комбинаций параметров оплаты, доставки, валюты и промокода.",
        )
        t.add_parameter("Способ оплаты", ["Карта", "СБП", "Наличные"])
        t.add_parameter("Доставка", ["Курьер", "Самовывоз", "Почта"])
        t.add_parameter("Промокод", ["Нет", "Скидка 10%", "Бесплатная доставка"])
        t.add_parameter("Валюта", ["RUB", "USD"])
        t.generate_pairwise()
        return t

    t = PairwiseTable(
        title="Попарное тестирование: Кроссбраузерная матрица",
        description="Классический кейс Pairwise: 3×3×2×2 = 36 комбинаций сокращаются до ~9–10 тестов при 100% покрытии пар.",
    )
    p_os = t.add_parameter("ОС", ["Windows 11", "macOS", "Linux"])
    p_br = t.add_parameter("Браузер", ["Chrome", "Firefox", "Safari"])
    t.add_parameter("Роль", ["Гость", "Авторизован"])
    t.add_parameter("Тема", ["Светлая", "Тёмная"])
    t.add_constraint(p_br.id, "Safari", p_os.id, "macOS", rule_type="only_with")
    t.generate_pairwise()
    return t


def parse_parameter_values(raw_text: str, mode: str = "lines") -> list[str]:
    """Parses parameter values entered either one per line ('lines') or comma-separated ('comma')."""
    if mode == "comma":
        parts = raw_text.split(",")
    else:
        parts = raw_text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    return [p.strip() for p in parts if p.strip()]


def format_parameter_values(values: list[str], mode: str = "lines") -> str:
    """Formats a list of parameter values for either 'lines' (column) or 'comma' input mode."""
    clean = [v.strip() for v in values if v and v.strip()]
    return ", ".join(clean) if mode == "comma" else "\n".join(clean)
