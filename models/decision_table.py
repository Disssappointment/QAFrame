"""
Core engine for QA Decision Table (Таблица принятия решений).
Implements ISTQB Decision Table Testing theory:
- Limited-entry & Extended-entry conditions and actions
- Full table generation (2^n / Cartesian product)
- Table collapsing / minimization (don't care '-')
- Completeness, redundancy, and contradiction validation
- Test case generation & export (JSON, CSV, Markdown, HTML, Excel .xlsx)
"""

from __future__ import annotations

import copy
import csv
import html as html_lib
import itertools
import json
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

DONT_CARE = "-"
ACTION_YES = "✓"
ACTION_NO = "—"


def _new_id(prefix: str) -> str:
    return f"{prefix}_{uuid.uuid4().hex[:8]}"


@dataclass
class Condition:
    id: str
    name: str
    entry_type: str = "limited"  # "limited" | "extended"
    possible_values: list[str] = field(default_factory=lambda: ["Да", "Нет"])

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "name": self.name,
            "entry_type": self.entry_type,
            "possible_values": list(self.possible_values),
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "Condition":
        entry_type = data.get("entry_type", "limited")
        default_vals = ["Да", "Нет"] if entry_type == "limited" else ["Значение 1", "Значение 2"]
        vals = data.get("possible_values") or default_vals
        return cls(
            id=str(data.get("id") or _new_id("c")),
            name=str(data.get("name", "Условие")),
            entry_type=entry_type,
            possible_values=[str(v) for v in vals],
        )


@dataclass
class Action:
    id: str
    name: str
    entry_type: str = "limited"  # "limited" | "extended"

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "name": self.name,
            "entry_type": self.entry_type,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "Action":
        return cls(
            id=str(data.get("id") or _new_id("a")),
            name=str(data.get("name", "Результат")),
            entry_type=str(data.get("entry_type", "limited")),
        )


@dataclass
class Rule:
    id: str
    conditions: dict[str, str] = field(default_factory=dict)
    actions: dict[str, str] = field(default_factory=dict)
    impossible: bool = False
    comment: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "conditions": dict(self.conditions),
            "actions": dict(self.actions),
            "impossible": bool(self.impossible),
            "comment": str(self.comment),
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "Rule":
        return cls(
            id=str(data.get("id") or "R1"),
            conditions={str(k): str(v) for k, v in data.get("conditions", {}).items()},
            actions={str(k): str(v) for k, v in data.get("actions", {}).items()},
            impossible=bool(data.get("impossible", False)),
            comment=str(data.get("comment", "")),
        )


@dataclass
class ValidationReport:
    total_combinations: int
    covered_combinations: int
    coverage_percent: float
    missing_combinations: list[dict[str, str]]
    contradictions: list[tuple[str, str, dict[str, str]]]  # (rule_id_1, rule_id_2, combo)
    redundancies: list[tuple[str, str, dict[str, str]]]    # (rule_id_1, rule_id_2, combo)
    empty_action_rules: list[str]
    invalid_cells: list[tuple[str, str, str]]              # (rule_id, cond_name, value)
    warnings: list[str]

    @property
    def is_valid(self) -> bool:
        return (
            not self.contradictions
            and not self.redundancies
            and not self.invalid_cells
            and not self.empty_action_rules
            and (self.total_combinations == 0 or self.covered_combinations == self.total_combinations)
        )


class DecisionTable:
    """In-memory representation of a QA Decision Table."""

    def __init__(
        self,
        title: str = "Новая таблица принятия решений",
        description: str = "",
        conditions: list[Condition] | None = None,
        actions: list[Action] | None = None,
        rules: list[Rule] | None = None,
    ) -> None:
        self.title = title
        self.description = description
        self.conditions: list[Condition] = conditions if conditions is not None else []
        self.actions: list[Action] = actions if actions is not None else []
        self.rules: list[Rule] = rules if rules is not None else []

    def clone(self) -> "DecisionTable":
        return DecisionTable.from_dict(self.to_dict())

    # --- Condition management ---

    def add_condition(
        self,
        name: str,
        entry_type: str = "limited",
        possible_values: list[str] | None = None,
    ) -> Condition:
        if entry_type == "limited":
            vals = ["Да", "Нет"]
        else:
            vals = [v.strip() for v in (possible_values or ["Значение 1", "Значение 2"]) if v.strip()]
            if not vals:
                vals = ["Значение 1", "Значение 2"]
        cond = Condition(
            id=_new_id("c"),
            name=name.strip() or f"Условие {len(self.conditions) + 1}",
            entry_type=entry_type,
            possible_values=vals,
        )
        self.conditions.append(cond)
        default_val = vals[0]
        for rule in self.rules:
            rule.conditions[cond.id] = default_val
        return cond

    def update_condition(
        self,
        cond_id: str,
        name: str,
        entry_type: str,
        possible_values: list[str],
    ) -> None:
        for cond in self.conditions:
            if cond.id == cond_id:
                cond.name = name.strip() or cond.name
                cond.entry_type = entry_type
                if entry_type == "limited":
                    cond.possible_values = ["Да", "Нет"]
                else:
                    clean = [v.strip() for v in possible_values if v.strip()]
                    cond.possible_values = clean or ["Значение 1", "Значение 2"]
                return

    def remove_condition(self, cond_id: str) -> None:
        self.conditions = [c for c in self.conditions if c.id != cond_id]
        for rule in self.rules:
            rule.conditions.pop(cond_id, None)

    def move_condition(self, cond_id: str, delta: int) -> bool:
        idx = next((i for i, c in enumerate(self.conditions) if c.id == cond_id), -1)
        if idx < 0:
            return False
        new_idx = idx + delta
        if 0 <= new_idx < len(self.conditions):
            self.conditions[idx], self.conditions[new_idx] = (
                self.conditions[new_idx],
                self.conditions[idx],
            )
            return True
        return False

    # --- Action management ---

    def add_action(self, name: str, entry_type: str = "limited") -> Action:
        act = Action(
            id=_new_id("a"),
            name=name.strip() or f"Результат {len(self.actions) + 1}",
            entry_type=entry_type,
        )
        self.actions.append(act)
        for rule in self.rules:
            rule.actions[act.id] = ACTION_NO if entry_type == "limited" else ""
        return act

    def update_action(self, act_id: str, name: str, entry_type: str) -> None:
        for act in self.actions:
            if act.id == act_id:
                act.name = name.strip() or act.name
                act.entry_type = entry_type
                return

    def remove_action(self, act_id: str) -> None:
        self.actions = [a for a in self.actions if a.id != act_id]
        for rule in self.rules:
            rule.actions.pop(act_id, None)

    def move_action(self, act_id: str, delta: int) -> bool:
        idx = next((i for i, a in enumerate(self.actions) if a.id == act_id), -1)
        if idx < 0:
            return False
        new_idx = idx + delta
        if 0 <= new_idx < len(self.actions):
            self.actions[idx], self.actions[new_idx] = (
                self.actions[new_idx],
                self.actions[idx],
            )
            return True
        return False

    # --- Rule management ---

    def add_rule(
        self,
        conditions: dict[str, str] | None = None,
        actions: dict[str, str] | None = None,
        impossible: bool = False,
        comment: str = "",
    ) -> Rule:
        cond_map = {}
        for c in self.conditions:
            if conditions and c.id in conditions:
                cond_map[c.id] = conditions[c.id]
            else:
                cond_map[c.id] = c.possible_values[0] if c.possible_values else "Да"
        act_map = {}
        for a in self.actions:
            if actions and a.id in actions:
                act_map[a.id] = actions[a.id]
            else:
                act_map[a.id] = ACTION_NO if a.entry_type == "limited" else ""
        rule = Rule(
            id=f"R{len(self.rules) + 1}",
            conditions=cond_map,
            actions=act_map,
            impossible=impossible,
            comment=comment,
        )
        self.rules.append(rule)
        return rule

    def duplicate_rule(self, rule_idx: int) -> Rule | None:
        if not (0 <= rule_idx < len(self.rules)):
            return None
        src = self.rules[rule_idx]
        new_rule = Rule(
            id="",
            conditions=dict(src.conditions),
            actions=dict(src.actions),
            impossible=src.impossible,
            comment=src.comment,
        )
        self.rules.insert(rule_idx + 1, new_rule)
        self.renumber_rules()
        return new_rule

    def remove_rule(self, rule_idx: int) -> bool:
        if not (0 <= rule_idx < len(self.rules)):
            return False
        self.rules.pop(rule_idx)
        self.renumber_rules()
        return True

    def move_rule(self, rule_idx: int, delta: int) -> bool:
        new_idx = rule_idx + delta
        if 0 <= rule_idx < len(self.rules) and 0 <= new_idx < len(self.rules):
            self.rules[rule_idx], self.rules[new_idx] = (
                self.rules[new_idx],
                self.rules[rule_idx],
            )
            self.renumber_rules()
            return True
        return False

    def renumber_rules(self) -> None:
        for i, rule in enumerate(self.rules, start=1):
            rule.id = f"R{i}"

    # --- QA Theory Operations ---

    def theoretical_combinations_count(self) -> int:
        if not self.conditions:
            return 0
        total = 1
        for c in self.conditions:
            total *= max(1, len(c.possible_values))
        return total

    def generate_full_table(self, max_rules: int = 256) -> tuple[bool, str]:
        """Generates all theoretical combinations (2^n or Cartesian product)."""
        if not self.conditions:
            return False, "Добавьте хотя бы одно условие перед генерацией правил."
        total = self.theoretical_combinations_count()
        if total > max_rules:
            return (
                False,
                f"Слишком много комбинаций ({total} > {max_rules}). "
                "Уменьшите число условий или значений, либо добавляйте правила вручную.",
            )

        # Preserve existing rule actions/comments if a concrete combo already matches
        existing_by_combo: dict[tuple[str, ...], Rule] = {}
        for rule in self.rules:
            for combo in self._expand_rule(rule):
                if combo not in existing_by_combo:
                    existing_by_combo[combo] = rule

        value_lists = [c.possible_values for c in self.conditions]
        new_rules: list[Rule] = []
        for idx, combo in enumerate(itertools.product(*value_lists), start=1):
            cond_map = {c.id: val for c, val in zip(self.conditions, combo)}
            prev = existing_by_combo.get(combo)
            if prev:
                act_map = {
                    a.id: prev.actions.get(a.id, ACTION_NO if a.entry_type == "limited" else "")
                    for a in self.actions
                }
                impossible = prev.impossible
                comment = prev.comment
            else:
                act_map = {
                    a.id: (ACTION_NO if a.entry_type == "limited" else "")
                    for a in self.actions
                }
                impossible = False
                comment = ""
            new_rules.append(
                Rule(
                    id=f"R{idx}",
                    conditions=cond_map,
                    actions=act_map,
                    impossible=impossible,
                    comment=comment,
                )
            )
        self.rules = new_rules
        return True, f"Сгенерировано правил: {len(self.rules)} (полное покрытие 100%)."

    def _expand_rule(self, rule: Rule) -> list[tuple[str, ...]]:
        """Expands '-' (don't care) wildcards into concrete condition value tuples."""
        if not self.conditions:
            return []
        per_cond_options: list[list[str]] = []
        for c in self.conditions:
            val = rule.conditions.get(c.id, "")
            if val == DONT_CARE:
                per_cond_options.append(list(c.possible_values))
            else:
                per_cond_options.append([val])
        return list(itertools.product(*per_cond_options))

    def _action_signature(self, rule: Rule) -> tuple[Any, ...]:
        return (
            rule.impossible,
            tuple(
                (a.id, (rule.actions.get(a.id, "") or "").strip())
                for a in self.actions
            ),
        )

    def collapse_table(self) -> int:
        """
        Collapses / minimizes the decision table according to ISTQB theory.
        Merges groups of rules that:
          - have identical action signatures (and same impossible flag)
          - are identical on all conditions except one condition `c`
          - cover all possible values of `c`
        Replaces that condition's value with '-' (Don't Care) and repeats until stable.
        Returns the number of removed rules.
        """
        if not self.conditions or len(self.rules) < 2:
            return 0

        original_count = len(self.rules)

        # Step 1: Deduplicate identical rules
        unique_rules: list[Rule] = []
        seen_keys: set[tuple[Any, ...]] = set()
        for r in self.rules:
            key = (
                tuple(r.conditions.get(c.id, "") for c in self.conditions),
                self._action_signature(r),
            )
            if key not in seen_keys:
                seen_keys.add(key)
                unique_rules.append(copy.deepcopy(r))

        # Step 2: Iterative collapsing across each condition
        changed = True
        while changed:
            changed = False
            for cond_idx, cond in enumerate(self.conditions):
                required_vals = set(cond.possible_values)
                if len(required_vals) < 2:
                    continue

                # Group rules by (all other conditions, action_signature)
                groups: dict[tuple[Any, ...], list[int]] = {}
                for i, r in enumerate(unique_rules):
                    other_conds = tuple(
                        r.conditions.get(c.id, "")
                        for j, c in enumerate(self.conditions)
                        if j != cond_idx
                    )
                    group_key = (other_conds, self._action_signature(r))
                    groups.setdefault(group_key, []).append(i)

                merged_indices: set[int] = set()
                new_rules_to_add: list[Rule] = []

                for indices in groups.values():
                    if len(indices) < 2:
                        continue
                    # Check if there is already a DONT_CARE in this group (subsumes specific values)
                    dc_idx = next(
                        (i for i in indices if unique_rules[i].conditions.get(cond.id) == DONT_CARE),
                        None,
                    )
                    if dc_idx is not None:
                        for i in indices:
                            if i != dc_idx:
                                merged_indices.add(i)
                        if len(indices) > 1:
                            changed = True
                        continue

                    # Check if concrete values in this group cover all possible_values
                    val_to_idx: dict[str, int] = {}
                    for i in indices:
                        v = unique_rules[i].conditions.get(cond.id, "")
                        if v in required_vals and v not in val_to_idx:
                            val_to_idx[v] = i

                    if set(val_to_idx.keys()) == required_vals:
                        chosen = list(val_to_idx.values())
                        base_rule = copy.deepcopy(unique_rules[chosen[0]])
                        base_rule.conditions[cond.id] = DONT_CARE
                        comments = [
                            unique_rules[i].comment.strip()
                            for i in chosen
                            if unique_rules[i].comment.strip()
                        ]
                        base_rule.comment = "; ".join(dict.fromkeys(comments))
                        for i in chosen:
                            merged_indices.add(i)
                        new_rules_to_add.append(base_rule)
                        changed = True

                if merged_indices:
                    next_list = [
                        r for i, r in enumerate(unique_rules) if i not in merged_indices
                    ]
                    next_list.extend(new_rules_to_add)
                    unique_rules = next_list
                    break

        self.rules = unique_rules
        self.renumber_rules()
        return original_count - len(self.rules)

    def validate(self, max_expand_combinations: int = 4096) -> ValidationReport:
        """Validates completeness, contradictions, redundancies, and cell integrity."""
        warnings: list[str] = []
        invalid_cells: list[tuple[str, str, str]] = []
        empty_action_rules: list[str] = []
        contradictions: list[tuple[str, str, dict[str, str]]] = []
        redundancies: list[tuple[str, str, dict[str, str]]] = []
        missing_combinations: list[dict[str, str]] = []

        if not self.conditions:
            warnings.append("Не добавлено ни одного условия.")
        if not self.actions:
            warnings.append("Не добавлено ни одного результата (действия).")
        if not self.rules:
            warnings.append("В таблице пока нет правил.")

        total_combos = self.theoretical_combinations_count()

        # Check cell values & empty actions
        for rule in self.rules:
            for c in self.conditions:
                val = rule.conditions.get(c.id, "")
                if val != DONT_CARE and val not in c.possible_values:
                    invalid_cells.append((rule.id, c.name, val))
            if not rule.impossible and self.actions:
                has_action = any(
                    (
                        (a.entry_type == "limited" and rule.actions.get(a.id) == ACTION_YES)
                        or (
                            a.entry_type == "extended"
                            and (rule.actions.get(a.id, "").strip() not in ("", ACTION_NO))
                        )
                    )
                    for a in self.actions
                )
                if not has_action:
                    empty_action_rules.append(rule.id)

        if not self.conditions or total_combos == 0:
            return ValidationReport(
                total_combinations=0,
                covered_combinations=0,
                coverage_percent=0.0,
                missing_combinations=[],
                contradictions=[],
                redundancies=[],
                empty_action_rules=empty_action_rules,
                invalid_cells=invalid_cells,
                warnings=warnings,
            )

        if total_combos > max_expand_combinations:
            warnings.append(
                f"Теоретическое число комбинаций ({total_combos}) превышает лимит автоматической "
                f"проверки ({max_expand_combinations}). Проверка полноты и конфликтов пропущена."
            )
            return ValidationReport(
                total_combinations=total_combos,
                covered_combinations=0,
                coverage_percent=0.0,
                missing_combinations=[],
                contradictions=[],
                redundancies=[],
                empty_action_rules=empty_action_rules,
                invalid_cells=invalid_cells,
                warnings=warnings,
            )

        # Map each valid concrete combination to the rules that cover it
        all_combos_list = list(itertools.product(*(c.possible_values for c in self.conditions)))
        all_combos_set = set(all_combos_list)
        combo_to_rules: dict[tuple[str, ...], list[Rule]] = {}

        for rule in self.rules:
            for combo in self._expand_rule(rule):
                if combo in all_combos_set:
                    combo_to_rules.setdefault(combo, []).append(rule)

        covered_count = len(combo_to_rules)
        coverage_pct = (covered_count / total_combos) * 100.0 if total_combos else 0.0

        # Missing combinations (cap list at 25 for display)
        for combo in all_combos_list:
            if combo not in combo_to_rules:
                if len(missing_combinations) < 25:
                    missing_combinations.append(
                        {c.name: v for c, v in zip(self.conditions, combo)}
                    )

        # Contradictions & redundancies
        seen_contradiction_pairs: set[tuple[str, str]] = set()
        seen_redundancy_pairs: set[tuple[str, str]] = set()
        for combo, covering_rules in combo_to_rules.items():
            if len(covering_rules) < 2:
                continue
            combo_dict = {c.name: v for c, v in zip(self.conditions, combo)}
            for i in range(len(covering_rules)):
                for j in range(i + 1, len(covering_rules)):
                    r1, r2 = covering_rules[i], covering_rules[j]
                    pair = (r1.id, r2.id)
                    if self._action_signature(r1) != self._action_signature(r2):
                        if pair not in seen_contradiction_pairs:
                            seen_contradiction_pairs.add(pair)
                            contradictions.append((r1.id, r2.id, combo_dict))
                    else:
                        if pair not in seen_redundancy_pairs:
                            seen_redundancy_pairs.add(pair)
                            redundancies.append((r1.id, r2.id, combo_dict))

        return ValidationReport(
            total_combinations=total_combos,
            covered_combinations=covered_count,
            coverage_percent=round(coverage_pct, 1),
            missing_combinations=missing_combinations,
            contradictions=contradictions,
            redundancies=redundancies,
            empty_action_rules=empty_action_rules,
            invalid_cells=invalid_cells,
            warnings=warnings,
        )

    def generate_test_cases(self) -> list[dict[str, str]]:
        """Converts active rules into structured QA test cases."""
        cases: list[dict[str, str]] = []
        tc_num = 1
        for rule in self.rules:
            if rule.impossible:
                continue
            cond_parts = []
            for c in self.conditions:
                val = rule.conditions.get(c.id, "")
                if val == DONT_CARE:
                    cond_parts.append(f"{c.name}: любое (не важно)")
                else:
                    cond_parts.append(f"{c.name}: {val}")

            act_parts = []
            for a in self.actions:
                val = (rule.actions.get(a.id, "") or "").strip()
                if a.entry_type == "limited":
                    if val == ACTION_YES:
                        act_parts.append(a.name)
                else:
                    if val and val != ACTION_NO:
                        act_parts.append(f"{a.name}: {val}")

            cases.append(
                {
                    "tc_id": f"TC-{tc_num:02d}",
                    "rule_id": rule.id,
                    "title": f"Проверка правила {rule.id}",
                    "preconditions": "; ".join(cond_parts) if cond_parts else "—",
                    "expected_result": "; ".join(act_parts) if act_parts else "Нет действий",
                    "comment": rule.comment,
                }
            )
            tc_num += 1
        return cases

    # --- Serialization ---

    def to_dict(self) -> dict[str, Any]:
        return {
            "version": "1.0",
            "title": self.title,
            "description": self.description,
            "conditions": [c.to_dict() for c in self.conditions],
            "actions": [a.to_dict() for a in self.actions],
            "rules": [r.to_dict() for r in self.rules],
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "DecisionTable":
        return cls(
            title=str(data.get("title", "Таблица принятия решений")),
            description=str(data.get("description", "")),
            conditions=[Condition.from_dict(c) for c in data.get("conditions", [])],
            actions=[Action.from_dict(a) for a in data.get("actions", [])],
            rules=[Rule.from_dict(r) for r in data.get("rules", [])],
        )

    def save_json(self, path: str | Path) -> None:
        Path(path).write_text(
            json.dumps(self.to_dict(), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    @classmethod
    def load_json(cls, path: str | Path) -> "DecisionTable":
        data = json.loads(Path(path).read_text(encoding="utf-8"))
        return cls.from_dict(data)

    # --- Exports ---

    def export_csv(self, path: str | Path) -> None:
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f, delimiter=";")
            writer.writerow([self.title])
            if self.description:
                writer.writerow([self.description])
            writer.writerow([])
            headers = ["Тип", "Условие / Результат"] + [
                f"{r.id} (N/A)" if r.impossible else r.id for r in self.rules
            ]
            writer.writerow(headers)
            for c in self.conditions:
                row = ["Условие", c.name] + [r.conditions.get(c.id, "") for r in self.rules]
                writer.writerow(row)
            for a in self.actions:
                row = ["Результат", a.name] + [
                    "N/A" if r.impossible else r.actions.get(a.id, "")
                    for r in self.rules
                ]
                writer.writerow(row)
            if any(r.comment for r in self.rules):
                row = ["Примечание", "Комментарий"] + [r.comment for r in self.rules]
                writer.writerow(row)

    def export_markdown(self, path: str | Path) -> None:
        lines: list[str] = [f"# {self.title}", ""]
        if self.description:
            lines.extend([self.description, ""])

        rule_headers = [f"{r.id} (N/A)" if r.impossible else r.id for r in self.rules]
        header = "| Тип | Условие / Результат | " + " | ".join(rule_headers) + " |"
        sep = "| --- | --- | " + " | ".join(["---"] * len(self.rules)) + " |"
        lines.extend([header, sep])

        for c in self.conditions:
            vals = " | ".join(r.conditions.get(c.id, "") for r in self.rules)
            lines.append(f"| Условие | {c.name} | {vals} |")
        for a in self.actions:
            vals = " | ".join(
                "N/A" if r.impossible else (r.actions.get(a.id, "") or "—")
                for r in self.rules
            )
            lines.append(f"| Результат | {a.name} | {vals} |")
        if any(r.comment for r in self.rules):
            vals = " | ".join(r.comment or "—" for r in self.rules)
            lines.append(f"| Комментарий | — | {vals} |")

        cases = self.generate_test_cases()
        if cases:
            lines.extend(["", "## Тест-кейсы", ""])
            lines.append("| ID | Правило | Условия (входные данные) | Ожидаемый результат | Комментарий |")
            lines.append("| --- | --- | --- | --- | --- |")
            for tc in cases:
                lines.append(
                    f"| {tc['tc_id']} | {tc['rule_id']} | {tc['preconditions']} | "
                    f"{tc['expected_result']} | {tc['comment'] or '—'} |"
                )

        Path(path).write_text("\n".join(lines) + "\n", encoding="utf-8")

    def export_html(self, path: str | Path) -> None:
        esc = html_lib.escape
        report = self.validate()
        rule_ths = "".join(
            f"<th class='{'na' if r.impossible else ''}'>{esc(r.id)}"
            f"{'<br><small>N/A</small>' if r.impossible else ''}</th>"
            for r in self.rules
        )
        rows_html: list[str] = []
        rows_html.append(
            f"<tr class='section-row'><td colspan='{len(self.rules) + 1}'>УСЛОВИЯ (Conditions)</td></tr>"
        )
        for c in self.conditions:
            cells = []
            for r in self.rules:
                val = r.conditions.get(c.id, "")
                cls = "yes" if val == "Да" else ("no" if val == "Нет" else ("dc" if val == DONT_CARE else ""))
                if r.impossible:
                    cls += " na"
                cells.append(f"<td class='center {cls}'>{esc(val)}</td>")
            rows_html.append(f"<tr><td class='label'>{esc(c.name)}</td>{''.join(cells)}</tr>")

        rows_html.append(
            f"<tr class='section-row'><td colspan='{len(self.rules) + 1}'>РЕЗУЛЬТАТЫ / ДЕЙСТВИЯ (Actions)</td></tr>"
        )
        for a in self.actions:
            cells = []
            for r in self.rules:
                if r.impossible:
                    cells.append("<td class='center na'>N/A</td>")
                else:
                    val = r.actions.get(a.id, "") or ACTION_NO
                    cls = "act-yes" if val == ACTION_YES else ("dc" if val == ACTION_NO else "")
                    cells.append(f"<td class='center {cls}'>{esc(val)}</td>")
            rows_html.append(f"<tr><td class='label'>{esc(a.name)}</td>{''.join(cells)}</tr>")

        cases = self.generate_test_cases()
        tc_rows = "".join(
            f"<tr><td><b>{esc(tc['tc_id'])}</b></td><td>{esc(tc['rule_id'])}</td>"
            f"<td>{esc(tc['preconditions'])}</td><td>{esc(tc['expected_result'])}</td>"
            f"<td>{esc(tc['comment'] or '—')}</td></tr>"
            for tc in cases
        )

        doc = f"""<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8">
<title>{esc(self.title)}</title>
<style>
  body {{ font-family: 'Segoe UI', Arial, sans-serif; margin: 28px; color: #1e293b; background: #f8fafc; }}
  h1 {{ margin: 0 0 6px; color: #0f172a; }}
  p.desc {{ color: #475569; margin: 0 0 16px; }}
  .stats {{ display: flex; gap: 16px; margin-bottom: 18px; flex-wrap: wrap; }}
  .stat {{ background: #fff; border: 1px solid #cbd5e1; border-radius: 8px; padding: 10px 16px; font-size: 14px; }}
  table {{ border-collapse: collapse; width: 100%; background: #fff; margin-bottom: 24px; box-shadow: 0 1px 3px rgba(0,0,0,.06); }}
  th, td {{ border: 1px solid #cbd5e1; padding: 8px 10px; font-size: 14px; }}
  th {{ background: #1e3a5f; color: #fff; }}
  tr.section-row td {{ background: #e2e8f0; font-weight: 700; color: #334155; font-size: 12px; letter-spacing: .04em; }}
  td.label {{ font-weight: 500; min-width: 240px; }}
  td.center {{ text-align: center; }}
  td.yes {{ background: #dcfce7; color: #166534; font-weight: 600; }}
  td.no {{ background: #fee2e2; color: #991b1b; font-weight: 600; }}
  td.dc {{ background: #f1f5f9; color: #64748b; }}
  td.act-yes {{ background: #dbeafe; color: #1d4ed8; font-weight: 700; font-size: 16px; }}
  td.na, th.na {{ background: #e5e7eb; color: #6b7280; text-decoration: line-through; }}
</style>
</head>
<body>
  <h1>{esc(self.title)}</h1>
  <p class="desc">{esc(self.description)}</p>
  <div class="stats">
    <div class="stat"><b>Условий:</b> {len(self.conditions)}</div>
    <div class="stat"><b>Результатов:</b> {len(self.actions)}</div>
    <div class="stat"><b>Правил:</b> {len(self.rules)}</div>
    <div class="stat"><b>Покрытие комбинаций:</b> {report.covered_combinations}/{report.total_combinations} ({report.coverage_percent}%)</div>
  </div>
  <table>
    <thead><tr><th>Условия и результаты</th>{rule_ths}</tr></thead>
    <tbody>{''.join(rows_html)}</tbody>
  </table>
  <h2>Сгенерированные тест-кейсы ({len(cases)})</h2>
  <table>
    <thead><tr><th>ID</th><th>Правило</th><th>Условия</th><th>Ожидаемый результат</th><th>Комментарий</th></tr></thead>
    <tbody>{tc_rows}</tbody>
  </table>
</body>
</html>"""
        Path(path).write_text(doc, encoding="utf-8")

    def export_xlsx(self, path: str | Path) -> None:
        import openpyxl
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Таблица решений"

        thin = Side(style="thin", color="CBD5E1")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        title_font = Font(name="Segoe UI", size=14, bold=True, color="0F172A")
        header_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
        section_font = Font(name="Segoe UI", size=10, bold=True, color="334155")
        label_font = Font(name="Segoe UI", size=10, bold=False, color="0F172A")

        header_fill = PatternFill("solid", fgColor="1E3A5F")
        section_fill = PatternFill("solid", fgColor="E2E8F0")
        yes_fill = PatternFill("solid", fgColor="DCFCE7")
        no_fill = PatternFill("solid", fgColor="FEE2E2")
        dc_fill = PatternFill("solid", fgColor="F1F5F9")
        act_fill = PatternFill("solid", fgColor="DBEAFE")
        na_fill = PatternFill("solid", fgColor="E5E7EB")

        ws["A1"] = self.title
        ws["A1"].font = title_font
        if self.description:
            ws["A2"] = self.description
            ws["A2"].font = Font(name="Segoe UI", size=10, italic=True, color="475569")

        start_row = 4
        # Header
        cell = ws.cell(row=start_row, column=1, value="Условия / Результаты")
        cell.font = header_font
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="left", vertical="center")

        for idx, r in enumerate(self.rules, start=2):
            c = ws.cell(
                row=start_row,
                column=idx,
                value=f"{r.id} (N/A)" if r.impossible else r.id,
            )
            c.font = header_font
            c.fill = na_fill if r.impossible else header_fill
            if r.impossible:
                c.font = Font(name="Segoe UI", size=10, bold=True, color="6B7280")
            c.border = border
            c.alignment = Alignment(horizontal="center", vertical="center")

        row_ptr = start_row + 1
        # Conditions section header
        sec = ws.cell(row=row_ptr, column=1, value="УСЛОВИЯ (Conditions)")
        sec.font = section_font
        sec.fill = section_fill
        for col_i in range(1, len(self.rules) + 2):
            ws.cell(row=row_ptr, column=col_i).fill = section_fill
            ws.cell(row=row_ptr, column=col_i).border = border
        row_ptr += 1

        for cond in self.conditions:
            lbl = ws.cell(row=row_ptr, column=1, value=cond.name)
            lbl.font = label_font
            lbl.border = border
            for idx, r in enumerate(self.rules, start=2):
                val = r.conditions.get(cond.id, "")
                c = ws.cell(row=row_ptr, column=idx, value=val)
                c.border = border
                c.alignment = Alignment(horizontal="center", vertical="center")
                if r.impossible:
                    c.fill = na_fill
                elif val == "Да":
                    c.fill = yes_fill
                    c.font = Font(name="Segoe UI", size=10, bold=True, color="166534")
                elif val == "Нет":
                    c.fill = no_fill
                    c.font = Font(name="Segoe UI", size=10, bold=True, color="991B1B")
                elif val == DONT_CARE:
                    c.fill = dc_fill
                    c.font = Font(name="Segoe UI", size=10, color="64748B")
            row_ptr += 1

        # Actions section header
        sec = ws.cell(row=row_ptr, column=1, value="РЕЗУЛЬТАТЫ / ДЕЙСТВИЯ (Actions)")
        sec.font = section_font
        for col_i in range(1, len(self.rules) + 2):
            ws.cell(row=row_ptr, column=col_i).fill = section_fill
            ws.cell(row=row_ptr, column=col_i).border = border
        row_ptr += 1

        for act in self.actions:
            lbl = ws.cell(row=row_ptr, column=1, value=act.name)
            lbl.font = label_font
            lbl.border = border
            for idx, r in enumerate(self.rules, start=2):
                val = "N/A" if r.impossible else (r.actions.get(act.id, "") or ACTION_NO)
                c = ws.cell(row=row_ptr, column=idx, value=val)
                c.border = border
                c.alignment = Alignment(horizontal="center", vertical="center")
                if r.impossible:
                    c.fill = na_fill
                elif val == ACTION_YES:
                    c.fill = act_fill
                    c.font = Font(name="Segoe UI", size=11, bold=True, color="1D4ED8")
                elif val == ACTION_NO:
                    c.fill = dc_fill
                    c.font = Font(name="Segoe UI", size=10, color="94A3B8")
            row_ptr += 1

        # Comments row
        if any(r.comment for r in self.rules):
            lbl = ws.cell(row=row_ptr, column=1, value="Комментарий")
            lbl.font = Font(name="Segoe UI", size=10, italic=True, color="475569")
            lbl.border = border
            for idx, r in enumerate(self.rules, start=2):
                c = ws.cell(row=row_ptr, column=idx, value=r.comment)
                c.border = border
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        ws.column_dimensions["A"].width = 38
        for col_i in range(2, len(self.rules) + 2):
            ws.column_dimensions[get_column_letter(col_i)].width = 14

        # Second sheet: Test Cases
        ws2 = wb.create_sheet("Тест-кейсы")
        tc_headers = ["ID", "Правило", "Условия (входные данные)", "Ожидаемый результат", "Комментарий"]
        for col_i, h in enumerate(tc_headers, start=1):
            c = ws2.cell(row=1, column=col_i, value=h)
            c.font = header_font
            c.fill = header_fill
            c.border = border
            c.alignment = Alignment(horizontal="center", vertical="center")

        for r_idx, tc in enumerate(self.generate_test_cases(), start=2):
            vals = [tc["tc_id"], tc["rule_id"], tc["preconditions"], tc["expected_result"], tc["comment"]]
            for col_i, v in enumerate(vals, start=1):
                c = ws2.cell(row=r_idx, column=col_i, value=v)
                c.border = border
                c.alignment = Alignment(
                    horizontal="center" if col_i <= 2 else "left",
                    vertical="top",
                    wrap_text=True,
                )

        ws2.column_dimensions["A"].width = 10
        ws2.column_dimensions["B"].width = 10
        ws2.column_dimensions["C"].width = 48
        ws2.column_dimensions["D"].width = 42
        ws2.column_dimensions["E"].width = 28

        wb.save(path)


# --- Built-in QA Theory Presets ---

def create_preset(preset_key: str) -> DecisionTable:
    if preset_key == "discount":
        table = DecisionTable(
            title="Расчёт скидки в интернет-магазине (Ограниченный вход)",
            description="Классическая задача QA: 3 бинарных условия -> 2³ = 8 правил. Попробуйте нажать «Свернуть таблицу»!",
        )
        c1 = table.add_condition("Новый клиент", "limited")
        c2 = table.add_condition("Есть карта лояльности", "limited")
        c3 = table.add_condition("Есть промокод", "limited")

        a1 = table.add_action("Скидка 15% (новый клиент)", "limited")
        a2 = table.add_action("Скидка 10% (карта лояльности)", "limited")
        a3 = table.add_action("Скидка 20% (промокод)", "limited")
        a4 = table.add_action("Без скидки (0%)", "limited")

        # 8 combinations
        combos = [
            ("Да", "Да", "Да", True, "", "", "", "", "Новый клиент не может уже иметь карту лояльности"),
            ("Да", "Да", "Нет", True, "", "", "", "", "Невозможная комбинация"),
            ("Да", "Нет", "Да", False, ACTION_NO, ACTION_NO, ACTION_YES, ACTION_NO, "Промокод не суммируется, берётся максимум"),
            ("Да", "Нет", "Нет", False, ACTION_YES, ACTION_NO, ACTION_NO, ACTION_NO, ""),
            ("Нет", "Да", "Да", False, ACTION_NO, ACTION_YES, ACTION_YES, ACTION_NO, "Карта + промокод суммируются (30%)"),
            ("Нет", "Да", "Нет", False, ACTION_NO, ACTION_YES, ACTION_NO, ACTION_NO, ""),
            ("Нет", "Нет", "Да", False, ACTION_NO, ACTION_NO, ACTION_YES, ACTION_NO, ""),
            ("Нет", "Нет", "Нет", False, ACTION_NO, ACTION_NO, ACTION_NO, ACTION_YES, ""),
        ]
        for v1, v2, v3, imp, r1, r2, r3, r4, comm in combos:
            table.add_rule(
                conditions={c1.id: v1, c2.id: v2, c3.id: v3},
                actions={a1.id: r1, a2.id: r2, a3.id: r3, a4.id: r4},
                impossible=imp,
                comment=comm,
            )
        return table

    if preset_key == "auth":
        table = DecisionTable(
            title="Авторизация пользователя (Пример для свёртки)",
            description="Проверка входа в систему. Нажмите «Свернуть таблицу», чтобы увидеть, как 8 правил сокращаются до 4 с помощью '-'.",
        )
        c1 = table.add_condition("Логин существует", "limited")
        c2 = table.add_condition("Пароль верный", "limited")
        c3 = table.add_condition("Аккаунт активен (не заблокирован)", "limited")

        a1 = table.add_action("Вход в личный кабинет", "limited")
        a2 = table.add_action("Ошибка: Неверный логин или пароль", "limited")
        a3 = table.add_action("Ошибка: Аккаунт заблокирован", "limited")

        combos = [
            ("Да", "Да", "Да", ACTION_YES, ACTION_NO, ACTION_NO),
            ("Да", "Да", "Нет", ACTION_NO, ACTION_NO, ACTION_YES),
            ("Да", "Нет", "Да", ACTION_NO, ACTION_YES, ACTION_NO),
            ("Да", "Нет", "Нет", ACTION_NO, ACTION_YES, ACTION_NO),
            ("Нет", "Да", "Да", ACTION_NO, ACTION_YES, ACTION_NO),
            ("Нет", "Да", "Нет", ACTION_NO, ACTION_YES, ACTION_NO),
            ("Нет", "Нет", "Да", ACTION_NO, ACTION_YES, ACTION_NO),
            ("Нет", "Нет", "Нет", ACTION_NO, ACTION_YES, ACTION_NO),
        ]
        for v1, v2, v3, r1, r2, r3 in combos:
            table.add_rule(
                conditions={c1.id: v1, c2.id: v2, c3.id: v3},
                actions={a1.id: r1, a2.id: r2, a3.id: r3},
            )
        return table

    if preset_key == "delivery":
        table = DecisionTable(
            title="Расчёт доставки (Расширенный вход / Extended-entry)",
            description="Пример таблицы с расширенным входом: условия принимают классы эквивалентности, а не только Да/Нет.",
        )
        c1 = table.add_condition("Сумма заказа", "extended", ["< 2000 ₽", "2000–5000 ₽", "> 5000 ₽"])
        c2 = table.add_condition("Тип доставки", "extended", ["Обычная", "Экспресс"])

        a1 = table.add_action("Стоимость доставки", "extended")
        a2 = table.add_action("Подарок к заказу", "limited")

        combos = [
            ("< 2000 ₽", "Обычная", "350 ₽", ACTION_NO),
            ("< 2000 ₽", "Экспресс", "700 ₽", ACTION_NO),
            ("2000–5000 ₽", "Обычная", "Бесплатно", ACTION_NO),
            ("2000–5000 ₽", "Экспресс", "400 ₽", ACTION_NO),
            ("> 5000 ₽", "Обычная", "Бесплатно", ACTION_YES),
            ("> 5000 ₽", "Экспресс", "Бесплатно", ACTION_YES),
        ]
        for v1, v2, r1, r2 in combos:
            table.add_rule(
                conditions={c1.id: v1, c2.id: v2},
                actions={a1.id: r1, a2.id: r2},
            )
        return table

    # Default empty starter table
    table = DecisionTable(
        title="Новая таблица принятия решений",
        description="Добавьте условия, результаты и правила или выберите готовый пример в меню «Шаблоны».",
    )
    table.add_condition("Условие 1", "limited")
    table.add_condition("Условие 2", "limited")
    table.add_action("Ожидаемый результат 1", "limited")
    table.generate_full_table()
    return table
