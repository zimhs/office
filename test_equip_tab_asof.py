"""설비재고·통합탱크 사이드바 업데이트 시 기준일 자동 기입."""
from __future__ import annotations

import datetime
import hashlib
import os
import tempfile
import unittest


def _load_asof_helpers():
    with open(os.path.join(os.path.dirname(__file__), "app.py"), encoding="utf-8") as f:
        src = f.read()
    ns = {
        "os": os,
        "datetime": datetime,
        "hashlib": hashlib,
    }

    def _slice(start: str, end: str) -> str:
        return src.split(start, 1)[1].split(end, 1)[0]

    exec("def _kst_today():" + _slice("def _kst_today():", "def _cache_has_dashboard_data"), ns)
    exec(
        "def get_saved_date(file_path):"
        + _slice("def get_saved_date(file_path):", "def get_display_df_with_sum"),
        ns,
    )
    return ns, src


class _Session(dict):
    def __getattr__(self, name):
        try:
            return self[name]
        except KeyError as e:
            raise AttributeError(name) from e

    def __setattr__(self, name, value):
        self[name] = value


class _FakeSt:
    def __init__(self):
        self.session_state = _Session()


class EquipAsofMappingTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.ns, cls.src = _load_asof_helpers()

    def test_sidebar_slots(self):
        fn = self.ns["_equip_asof_tab_for_sidebar_slot"]
        self.assertEqual(fn("tank"), "tab7")
        self.assertEqual(fn("vaporizer"), "tab7")
        self.assertEqual(fn("integrated"), "tab8")
        self.assertIsNone(fn("sales"))
        self.assertIsNone(fn("debt"))
        self.assertIsNone(fn("address"))
        self.assertIsNone(fn("industry"))

    def test_copied_names_stamp_only_equip_files(self):
        fn = self.ns["_equip_asof_tabs_for_copied_names"]
        self.assertEqual(fn(["탱크.csv"]), ("tab7",))
        self.assertEqual(fn(["기화기.csv"]), ("tab7",))
        self.assertEqual(fn(["통합탱크재고.csv"]), ("tab8",))
        self.assertEqual(set(fn(["탱크.csv", "통합탱크재고.csv"])), {"tab7", "tab8"})
        self.assertEqual(fn(["sales/202609.csv"]), ())
        self.assertEqual(fn(["주소.csv", "채권.csv"]), ())
        self.assertEqual(fn(["uproad/tank_cache.dat"]), ("tab7",))

    def test_kst_today_is_date(self):
        d = self.ns["_kst_today"]()
        self.assertIsInstance(d, datetime.date)


class EquipAsofStampTest(unittest.TestCase):
    def setUp(self):
        self.ns, _ = _load_asof_helpers()
        self.fake_st = _FakeSt()
        self.ns["st"] = self.fake_st

    def test_writes_tab7_and_tab8_files(self):
        with tempfile.TemporaryDirectory() as tmp:
            t7 = os.path.join(tmp, "tab7_date.txt")
            t8 = os.path.join(tmp, "tab8_date.txt")
            self.ns["TAB7_DATE_FILE"] = t7
            self.ns["TAB8_DATE_FILE"] = t8
            when = datetime.date(2026, 12, 18)
            self.ns["_stamp_equip_tab_asof"]("tab7", when)
            self.ns["_stamp_equip_tab_asof"]("tab8", when)
            self.assertEqual(self.ns["get_saved_date"](t7), when)
            self.assertEqual(self.ns["get_saved_date"](t8), when)
            self.assertEqual(self.fake_st.session_state["tab7_date"], when)
            self.assertEqual(self.fake_st.session_state["int_date"], when)
            self.assertEqual(self.fake_st.session_state["_equip_asof_force_tab7_date"], when)
            self.assertEqual(self.fake_st.session_state["_equip_asof_force_int_date"], when)

    def test_one_sidebar_update_sets_both_tabs(self):
        with tempfile.TemporaryDirectory() as tmp:
            t7 = os.path.join(tmp, "tab7_date.txt")
            t8 = os.path.join(tmp, "tab8_date.txt")
            self.ns["TAB7_DATE_FILE"] = t7
            self.ns["TAB8_DATE_FILE"] = t8
            self.ns["set_saved_date"](t7, datetime.date(2026, 11, 18))
            self.ns["set_saved_date"](t8, datetime.date(2026, 11, 18))
            when = datetime.date(2026, 12, 18)
            self.ns["_stamp_equip_tab_asof"]("tab7", when)
            self.assertEqual(self.ns["get_saved_date"](t7), when)
            self.assertEqual(self.ns["get_saved_date"](t8), when)

    def test_sales_update_date_moves_both_tabs_once(self):
        with tempfile.TemporaryDirectory() as tmp:
            t7 = os.path.join(tmp, "tab7_date.txt")
            t8 = os.path.join(tmp, "tab8_date.txt")
            self.ns["TAB7_DATE_FILE"] = t7
            self.ns["TAB8_DATE_FILE"] = t8
            self.ns["CACHE_DIR"] = tmp
            self.ns["set_saved_date"](t7, datetime.date(2026, 11, 18))
            self.ns["set_saved_date"](t8, datetime.date(2026, 11, 18))
            self.ns["_sync_equip_asof_from_sales_update"]("2026-12-17")
            self.assertEqual(self.ns["get_saved_date"](t7), datetime.date(2026, 12, 17))
            self.assertEqual(self.ns["get_saved_date"](t8), datetime.date(2026, 12, 17))
            self.ns["set_saved_date"](t7, datetime.date(2026, 12, 1))
            self.ns["_sync_equip_asof_from_sales_update"]("2026-12-17")
            self.assertEqual(self.ns["get_saved_date"](t7), datetime.date(2026, 12, 1))
            self.ns["_sync_equip_asof_from_sales_update"]("2026-12-18")
            self.assertEqual(self.ns["get_saved_date"](t7), datetime.date(2026, 12, 18))
            self.assertEqual(self.ns["get_saved_date"](t8), datetime.date(2026, 12, 18))

    def test_upload_stamps_once_per_bytes(self):
        with tempfile.TemporaryDirectory() as tmp:
            t7 = os.path.join(tmp, "tab7_date.txt")
            self.ns["TAB7_DATE_FILE"] = t7
            self.ns["TAB8_DATE_FILE"] = os.path.join(tmp, "tab8_date.txt")
            self.ns["_stamp_equip_tab_asof_on_new_upload"]("tank", b"abc")
            first = self.ns["get_saved_date"](t7)
            self.fake_st.session_state["tab7_date"] = datetime.date(2026, 11, 17)
            self.ns["set_saved_date"](t7, datetime.date(2026, 11, 17))
            self.ns["_stamp_equip_tab_asof_on_new_upload"]("tank", b"abc")
            self.assertEqual(self.ns["get_saved_date"](t7), datetime.date(2026, 11, 17))
            self.assertEqual(
                self.fake_st.session_state["tab7_date"], datetime.date(2026, 11, 17)
            )
            self.ns["_stamp_equip_tab_asof_on_new_upload"]("tank", b"abcd")
            self.assertEqual(self.ns["get_saved_date"](t7), first)


class EquipAsofWiringTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with open(os.path.join(os.path.dirname(__file__), "app.py"), encoding="utf-8") as f:
            cls.src = f.read()

    def test_sidebar_load_stamps_equip_slots_only(self):
        load = self.src.split("def _sidebar_run_connected_load", 1)[1].split(
            "def _sidebar_slot_load_button", 1
        )[0]
        self.assertIn("_equip_asof_tab_for_sidebar_slot(slot)", load)
        self.assertIn("_stamp_equip_tab_asof(_asof_tab)", load)
        self.assertIn("_sync_equip_asof_from_sales_update(latest_update_str)", self.src)
        self.assertIn("_equip_asof_date_input(TAB7_DATE_FILE, \"tab7_date\")", self.src)
        self.assertIn("_equip_asof_date_input(TAB8_DATE_FILE, \"int_date\")", self.src)
        self.assertNotIn('key="tab7_date"', self.src)
        self.assertNotIn('key="int_date"', self.src)
        self.assertNotIn('slot in ("sales", "debt") and _asof_tab', load)

    def test_uploaders_stamp_tank_vap_integrated(self):
        src = self.src
        self.assertIn('_stamp_equip_tab_asof_on_new_upload("tank", tank_bytes)', src)
        self.assertIn(
            '_stamp_equip_tab_asof_on_new_upload("vaporizer", vaporizer_bytes)', src
        )
        self.assertIn(
            '_stamp_equip_tab_asof_on_new_upload("integrated", int_bytes)', src
        )
        self.assertIn("_int_from_uploader", src)

    def test_drive_pull_stamps_from_copied_names(self):
        pull = self.src.split(
            'st.sidebar.button(\n        "↻ Drive 복사본에서 가져오기"', 1
        )[1]
        pull = pull.split("_drive_pull = st.session_state.pop", 1)[0]
        self.assertIn("_equip_asof_tabs_for_copied_names", pull)
        self.assertIn("_stamp_equip_tab_asof(_asof_tab)", pull)

    def test_other_tabs_not_given_asof_helpers(self):
        """채권·매출 칸 불러오기는 설비 기준일을 찍지 않는다."""
        load = self.src.split("def _sidebar_run_connected_load", 1)[1].split(
            "def _sidebar_slot_load_button", 1
        )[0]
        self.assertNotIn('if slot == "sales"', load.split("_asof_tab")[0][-80:] + "")
        mapping = self.src.split("def _equip_asof_tab_for_sidebar_slot", 1)[1].split(
            "def _equip_asof_tabs_for_copied_names", 1
        )[0]
        self.assertNotIn("sales", mapping)
        self.assertNotIn("debt", mapping)
        self.assertNotIn("address", mapping)


if __name__ == "__main__":
    unittest.main(verbosity=2)
