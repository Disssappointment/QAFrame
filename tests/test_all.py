"""Comprehensive unit tests for QA Test Design Studio v2.1."""

import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from models.decision_table import DecisionTable, create_preset as create_dt_preset
from models.ep_bva import EPBVATable, calculate_bva, create_ep_bva_preset
from models.pairwise import PairwiseTable, create_pairwise_preset
from models.workspace_io import (
    export_tabs_to_xlsx,
    import_xlsx_to_tabs,
    load_session,
    load_workspace_json,
    save_session,
    save_workspace_json,
)


class TestQAStudioV2(unittest.TestCase):
    def test_empty_new_areas_are_completely_empty(self) -> None:
        dt = DecisionTable(title="Новая таблица решений", description="", conditions=[], actions=[], rules=[])
        ep = EPBVATable(title="Новые классы эквивалентности", description="", bva_mode="3-point", rows=[])
        pw = PairwiseTable(title="Новое попарное тестирование", description="", parameters=[], constraints=[], test_cases=[])

        self.assertEqual(len(dt.conditions), 0)
        self.assertEqual(len(dt.actions), 0)
        self.assertEqual(len(dt.rules), 0)
        self.assertEqual(dt.validate().total_combinations, 0)

        self.assertEqual(len(ep.rows), 0)
        self.assertEqual(ep.unique_boundary_values(), [])

        self.assertEqual(len(pw.parameters), 0)
        self.assertEqual(len(pw.test_cases), 0)
        self.assertEqual(pw.get_stats().full_combinations, 0)

    def test_session_save_restore_and_clear_on_last_tab_close(self) -> None:
        dt = create_dt_preset("auth")
        ep = create_ep_bva_preset("chars_3_20")
        pw = create_pairwise_preset("crossbrowser")

        with tempfile.TemporaryDirectory() as tmp:
            sess = Path(tmp) / "session.json"
            # App closed while 3 projects are open -> must restore all 3 and active tab index 1
            save_session([dt, ep, pw], active_index=1, path=sess)
            restored, active_idx = load_session(path=sess)
            self.assertEqual(len(restored), 3)
            self.assertEqual(active_idx, 1)
            self.assertIsInstance(restored[0], DecisionTable)
            self.assertIsInstance(restored[1], EPBVATable)
            self.assertIsInstance(restored[2], PairwiseTable)

            # User closes last remaining tab -> empty session saved -> next open gets [] (only New Tab)
            save_session([], active_index=0, path=sess)
            restored_empty, empty_idx = load_session(path=sess)
            self.assertEqual(restored_empty, [])
            self.assertEqual(empty_idx, 0)

    def test_ep_bva_auto_calculator(self) -> None:
        inside, bva = calculate_bva("3, 20", mode="3-point")
        self.assertEqual(inside, "11")
        self.assertEqual(bva, "2, 3, 4, 19, 20, 21")

        _, bva_single = calculate_bva("21", mode="3-point")
        self.assertEqual(bva_single, "20, 21, 22")

        inside_z, bva_z = calculate_bva("0", mode="3-point")
        self.assertEqual(inside_z, "0")
        self.assertEqual(bva_z, "0")

    def test_ep_bva_range_generator(self) -> None:
        t = EPBVATable("Возраст")
        t.generate_from_range("Возраст", 18, 65, step=1, include_zero=True, mode="3-point")
        self.assertEqual(len(t.rows), 4)
        self.assertTrue(t.rows[0].is_valid)
        self.assertEqual(t.rows[0].boundaries, "18, 65")
        self.assertEqual(t.rows[0].boundary_values, "17, 18, 19, 64, 65, 66")

    def test_import_user_uploaded_ke_dz_xlsx(self) -> None:
        sample = Path("/working_dir/c_63bb8439c7ad5007/user_uploaded_files/ttl=63d/user_uploaded/КЭ ДЗ.xlsx")
        if not sample.exists():
            return
        tabs = import_xlsx_to_tabs(sample)
        self.assertEqual(len(tabs), 1)
        ep = tabs[0]
        self.assertIsInstance(ep, EPBVATable)
        self.assertEqual(len(ep.rows), 4)
        self.assertEqual(ep.rows[0].boundaries, "3, 20")
        self.assertEqual(ep.rows[0].boundary_values, "2, 3, 4, 19, 20, 21")
        self.assertEqual(ep.rows[3].boundaries, "0")

    def test_pairwise_all_pairs_and_constraints(self) -> None:
        pw = create_pairwise_preset("crossbrowser")
        stats = pw.get_stats()
        self.assertEqual(stats.full_combinations, 36)
        self.assertEqual(stats.pair_coverage_percent, 100.0)
        self.assertLess(stats.generated_cases, 16)
        os_id = pw.parameters[0].id
        br_id = pw.parameters[1].id
        for tc in pw.test_cases:
            if tc.values[br_id] == "Safari":
                self.assertEqual(tc.values[os_id], "macOS")

    def test_multi_tab_excel_and_json_roundtrip(self) -> None:
        dt = create_dt_preset("auth")
        dt.collapse_table()
        ep = create_ep_bva_preset("chars_3_20")
        pw = create_pairwise_preset("checkout")

        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp)
            json_path = p / "workspace.qastudio.json"
            save_workspace_json([dt, ep, pw], json_path)
            loaded_json = load_workspace_json(json_path)
            self.assertEqual(len(loaded_json), 3)

            xlsx_path = p / "workspace.xlsx"
            export_tabs_to_xlsx([dt, ep, pw], xlsx_path)
            loaded_xlsx = import_xlsx_to_tabs(xlsx_path)
            self.assertEqual(len(loaded_xlsx), 3)



    def test_pairwise_teremok_features(self) -> None:
        from models.pairwise import PairwiseTable
        from models.workspace_io import export_tabs_to_xlsx, import_xlsx_to_tabs
        import openpyxl, tempfile

        t = PairwiseTable(title="Teremok Test")
        self.assertFalse(t.show_expected_result)
        self.assertFalse(t.show_comment)

        p_os = t.add_parameter("ОС", ["Win", "macOS", "Linux", ""])
        p_br = t.add_parameter("Браузер", ["Chrome", "Safari"])
        p_th = t.add_parameter("Тема", ["Светлая", "Тёмная"])

        # Teremok 'only_with': Safari can exist ONLY with macOS
        t.add_constraint(p_br.id, "Safari", p_os.id, "macOS", rule_type="only_with")

        # 1. Full Cartesian enumeration: 3*2*2 = 12 total, minus 4 invalid (Win+Safari x2, Linux+Safari x2) = 8 valid
        ok_all, msg_all = t.generate_all_combinations()
        self.assertTrue(ok_all, msg_all)
        self.assertEqual(len(t.test_cases), 8)
        self.assertEqual(t.last_mode, "all")
        for tc in t.test_cases:
            if tc.values[p_br.id] == "Safari":
                self.assertEqual(tc.values[p_os.id], "macOS")

        # 2. Pairwise generation respecting 'only_with'
        ok_pw, msg_pw = t.generate_pairwise()
        self.assertTrue(ok_pw, msg_pw)
        self.assertEqual(t.last_mode, "pairwise")
        self.assertLessEqual(len(t.test_cases), 8)
        self.assertEqual(t.get_stats().pair_coverage_percent, 100.0)
        for tc in t.test_cases:
            if tc.values[p_br.id] == "Safari":
                self.assertEqual(tc.values[p_os.id], "macOS")

        # 3. Export omits Expected Result & Comment when OFF and empty
        with tempfile.TemporaryDirectory() as tmp:
            x_off = Path(tmp) / "pw_off.xlsx"
            export_tabs_to_xlsx([t], x_off)
            wb = openpyxl.load_workbook(x_off)
            ws = wb.active
            hdrs_off = [ws.cell(4, c).value for c in range(1, ws.max_column + 1)]
            self.assertNotIn("Ожидаемый результат", hdrs_off)
            self.assertNotIn("Комментарий", hdrs_off)

            # Toggle ON -> Export includes them
            t.show_expected_result = True
            t.show_comment = True
            x_on = Path(tmp) / "pw_on.xlsx"
            export_tabs_to_xlsx([t], x_on)
            wb2 = openpyxl.load_workbook(x_on)
            ws2 = wb2.active
            hdrs_on = [ws2.cell(4, c).value for c in range(1, ws2.max_column + 1)]
            self.assertIn("Ожидаемый результат", hdrs_on)
            self.assertIn("Комментарий", hdrs_on)

            # Round-trip JSON dict
            t2 = PairwiseTable.from_dict(t.to_dict())
            self.assertTrue(t2.show_expected_result)
            self.assertTrue(t2.show_comment)
            self.assertEqual(t2.constraints[0].rule_type, "only_with")


    def test_v24_session_source_paths_and_user_settings(self) -> None:
        from models.pairwise import format_parameter_values, parse_parameter_values
        from models.workspace_io import (
            get_user_setting,
            load_session_with_paths,
            set_user_setting,
        )

        dt = create_dt_preset("auth")
        pw = create_pairwise_preset("crossbrowser")

        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp)
            sess = p / "session.json"
            src1 = p / "auth.xlsx"
            save_session([dt, pw], active_index=1, path=sess, source_paths=[src1, None])
            models, active_idx, paths = load_session_with_paths(path=sess)
            self.assertEqual(len(models), 2)
            self.assertEqual(active_idx, 1)
            self.assertEqual(paths[0], src1)
            self.assertIsNone(paths[1])

            # Persistent user setting for parameter input mode
            settings_file = p / "settings.json"
            self.assertEqual(get_user_setting("pairwise_value_input_mode", "lines", path=settings_file), "lines")
            set_user_setting("pairwise_value_input_mode", "comma", path=settings_file)
            self.assertEqual(get_user_setting("pairwise_value_input_mode", "lines", path=settings_file), "comma")
            set_user_setting("pairwise_value_input_mode", "lines", path=settings_file)
            self.assertEqual(get_user_setting("pairwise_value_input_mode", "comma", path=settings_file), "lines")

            # Parsing and formatting both modes cleanly
            self.assertEqual(parse_parameter_values("Chrome\nFirefox\n\nSafari\n", "lines"), ["Chrome", "Firefox", "Safari"])
            self.assertEqual(parse_parameter_values("Chrome, Firefox, , Safari", "comma"), ["Chrome", "Firefox", "Safari"])
            self.assertEqual(format_parameter_values(["Win", "macOS"], "lines"), "Win\nmacOS")
            self.assertEqual(format_parameter_values(["Win", "macOS"], "comma"), "Win, macOS")

            # Independent tab overwrite check
            export_tabs_to_xlsx([dt], src1)
            loaded_a = import_xlsx_to_tabs(src1)[0]
            loaded_b = import_xlsx_to_tabs(src1)[0]
            loaded_a.title = "Изменённая вкладка A"
            export_tabs_to_xlsx([loaded_a], src1)
            # Untouched copy in memory stays independent
            self.assertNotEqual(loaded_b.title, loaded_a.title)
            self.assertEqual(import_xlsx_to_tabs(src1)[0].title, "Изменённая вкладка A")


    def test_v24_reference_owner_requires_save_as_on_other_tab(self) -> None:
        from models.workspace_io import FileReferenceTracker

        tracker = FileReferenceTracker()
        with tempfile.TemporaryDirectory() as tmp:
            f1 = Path(tmp) / "cases.xlsx"
            f2 = Path(tmp) / "cases_copy.xlsx"

            # Initially neither tab owns the file -> both can save directly
            self.assertFalse(tracker.is_occupied_by_other("tab_a", f1))
            self.assertFalse(tracker.is_occupied_by_other("tab_b", f1))

            # Tab A saves -> Tab A becomes the reference ('эталон')
            ver = tracker.mark_saved("tab_a", f1)
            self.assertEqual(ver, 1)
            self.assertFalse(tracker.is_occupied_by_other("tab_a", f1))

            # Tab B pointing to the same file is now occupied -> must prompt Save As
            self.assertTrue(tracker.is_occupied_by_other("tab_b", f1))
            self.assertTrue(tracker.is_stale(f1, 0))

            # Tab B saves as a new file -> Tab B owns f2, while Tab A still owns f1
            tracker.mark_saved("tab_b", f2)
            self.assertFalse(tracker.is_occupied_by_other("tab_b", f2))
            self.assertTrue(tracker.is_occupied_by_other("tab_b", f1))
            self.assertTrue(tracker.is_occupied_by_other("tab_a", f2))


    def test_v30_test_cases_suite_empty_and_xlsx_roundtrip(self) -> None:
        from models.test_cases import TEST_TYPE_OPTIONS, TestCaseSuite, compute_run_stats

        # New Test Cases area starts completely empty
        empty_suite = TestCaseSuite(title="Новый набор тест-кейсов")
        self.assertEqual(len(empty_suite.cases), 0)
        self.assertEqual(compute_run_stats(empty_suite.cases)["total"], 0)
        self.assertEqual(len(TEST_TYPE_OPTIONS), 38)

        # Populate cases, export to native QA Test Case Studio .xlsx, and auto-detect import back
        suite = TestCaseSuite(
            title="Скидки",
            cases=[
                {
                    "uid": "tc_1",
                    "id": "DIS-1",
                    "title": "Расчёт скидки авторизованному пользователю",
                    "project": "Учёба",
                    "module": "Расчёт скидки",
                    "priority": "High",
                    "severity": "Major",
                    "test_type": "Функциональное (Functional), Чёрный ящик (Black Box)",
                    "status": "Passed",
                    "automation": "Ручной",
                    "tags": "discount, R1",
                    "preconditions": "1. Пользователь авторизован",
                    "test_data": "Сумма 150 евро",
                    "steps": [
                        {"action": "Открыть корзину", "data": "", "expected": "Корзина открыта"},
                        {"action": "Применить скидку", "data": "150", "expected": "Скидка 10%"},
                    ],
                    "expected_result": "Итоговая сумма 135 евро",
                    "actual_result": "",
                    "postconditions": "",
                    "comments": "",
                    "show_expected": True,
                    "show_actual": False,
                    "show_postconditions": False,
                    "show_comments": False,
                    "updated_at": "2026-12-23 00:50",
                },
                {
                    "uid": "tc_2",
                    "id": "DIS-2",
                    "title": "Скидка при сумме менее 100 евро",
                    "priority": "Medium",
                    "status": "Failed",
                    "tags": "discount, R3",
                    "steps": [{"action": "Проверить итог", "data": "50", "expected": "Скидки нет"}],
                },
            ],
            all_tags=["discount", "R1", "R2", "R3"],
        )
        stats = suite.get_run_stats()
        self.assertEqual(stats["total"], 2)
        self.assertEqual(stats["passed"], 1)
        self.assertEqual(stats["failed"], 1)
        self.assertEqual(stats["pass_rate"], 50)

        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp)
            xlsx_path = p / "discounts.xlsx"
            export_tabs_to_xlsx([suite], xlsx_path)

            # Auto-detecting import restores TestCaseSuite with cases, steps, and _meta tags
            imported = import_xlsx_to_tabs(xlsx_path)
            self.assertEqual(len(imported), 1)
            self.assertIsInstance(imported[0], TestCaseSuite)
            imp_suite: TestCaseSuite = imported[0]
            self.assertEqual(len(imp_suite.cases), 2)
            self.assertEqual(imp_suite.cases[0]["id"], "DIS-1")
            self.assertEqual(len(imp_suite.cases[0]["steps"]), 2)
            self.assertIn("R2", imp_suite.all_tags)

            # Session roundtrip with all 4 QAFrame areas
            sess = p / "session.json"
            dt = create_dt_preset("auth")
            save_session([dt, imp_suite], active_index=1, path=sess, source_paths=[None, xlsx_path])
            restored, act_i = load_session(path=sess)
            self.assertEqual(len(restored), 2)
            self.assertEqual(act_i, 1)
            self.assertIsInstance(restored[1], TestCaseSuite)


    def test_v30_filename_sanitize_and_rename_tracker(self) -> None:
        from models.workspace_io import FileReferenceTracker, sanitize_filename_stem

        self.assertEqual(sanitize_filename_stem('Скидки: v1 / тест?*'), "Скидки v1  тест")
        self.assertEqual(sanitize_filename_stem("   ... "), "QAFrame")

        tracker = FileReferenceTracker()
        with tempfile.TemporaryDirectory() as tmp:
            old_p = Path(tmp) / "old_suite.xlsx"
            new_p = Path(tmp) / "new_suite.xlsx"
            tracker.mark_saved("tab_1", old_p)
            tracker.rename_path("tab_1", old_p, new_p)
            self.assertFalse(tracker.is_occupied_by_other("tab_2", old_p))
            self.assertTrue(tracker.is_occupied_by_other("tab_2", new_p))
            self.assertFalse(tracker.is_occupied_by_other("tab_1", new_p))



    def test_v30_increment_case_id(self) -> None:
        from models.test_cases import increment_case_id

        self.assertEqual(increment_case_id("TC-001", ["TC-001"]), "TC-002")
        self.assertEqual(increment_case_id("TC-001", ["TC-001", "TC-002"]), "TC-003")
        self.assertEqual(increment_case_id("AUTH-09", ["AUTH-09"]), "AUTH-10")
        self.assertEqual(increment_case_id("5", ["5"]), "6")
        self.assertEqual(increment_case_id("LOGIN", ["LOGIN"]), "LOGIN-2")
        self.assertEqual(increment_case_id("LOGIN", ["LOGIN", "LOGIN-2"]), "LOGIN-3")


if __name__ == "__main__":
    unittest.main()
