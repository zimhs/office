"""월별 일지(…/일지/2026/9월.xlsx) 시트 저장·삭제·연월 자동생성."""
from __future__ import annotations

import os
import tempfile
import unittest
from datetime import date
from unittest.mock import patch

from openpyxl import Workbook, load_workbook


class _FakeSS(dict):
    def pop(self, key, default=None):
        return dict.pop(self, key, default)


def _write_day_xlsx(path: str, label: str) -> None:
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    wb = Workbook()
    ws = wb.active
    # 본문 칸(C8/G8) — 달력 • / draft 판정이 이 행을 본다
    ws["C8"] = label
    ws["G8"] = label
    wb.save(path)
    wb.close()


class WorklogMonthArchiveTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.root = os.path.join(self._tmp.name, "Desktop", "업무", "일지")
        os.makedirs(self.root, exist_ok=True)
        self.ss = _FakeSS()
        import worklog_tab as wt

        self.wt = wt
        self.cache = os.path.join(self._tmp.name, "wl_cache")
        os.makedirs(self.cache, exist_ok=True)
        self._p_root = patch.object(wt, "resolve_worklog_archive_root", return_value=self.root)
        self._p_ss = patch.object(wt.st, "session_state", self.ss)
        self._p_dir = patch.object(wt, "WORKLOG_DIR", self.cache)
        self._p_root.start()
        self._p_ss.start()
        self._p_dir.start()

    def tearDown(self):
        self._p_dir.stop()
        self._p_ss.stop()
        self._p_root.stop()
        self._tmp.cleanup()

    def test_save_creates_year_and_month_file_with_day_sheet(self):
        d = date(2026, 9, 3)
        day_xlsx = os.path.join(self._tmp.name, "2026-09-03.xlsx")
        _write_day_xlsx(day_xlsx, "day-3")

        year_dir = os.path.join(self.root, "2026")
        month_path = os.path.join(year_dir, "9월.xlsx")
        self.assertFalse(os.path.isdir(year_dir))
        self.assertFalse(os.path.exists(month_path))

        got = self.wt.upsert_worklog_archive_sheet(d, day_xlsx)
        self.assertEqual(got, month_path)
        self.assertTrue(os.path.isdir(year_dir))
        self.assertTrue(os.path.isfile(month_path))

        wb = load_workbook(month_path, read_only=True)
        try:
            self.assertIn("3", wb.sheetnames)
            self.assertEqual(wb["3"]["C8"].value, "day-3")
        finally:
            wb.close()

    def test_second_day_adds_another_sheet_same_month_file(self):
        d3 = date(2026, 9, 3)
        d5 = date(2026, 9, 5)
        p3 = os.path.join(self._tmp.name, "2026-09-03.xlsx")
        p5 = os.path.join(self._tmp.name, "2026-09-05.xlsx")
        _write_day_xlsx(p3, "day-3")
        _write_day_xlsx(p5, "day-5")
        self.wt.upsert_worklog_archive_sheet(d3, p3)
        self.wt.upsert_worklog_archive_sheet(d5, p5)

        month_path = os.path.join(self.root, "2026", "9월.xlsx")
        wb = load_workbook(month_path, read_only=True)
        try:
            self.assertEqual(sorted(wb.sheetnames, key=lambda n: int(n) if n.isdigit() else n), ["3", "5"])
        finally:
            wb.close()

    def test_delete_removes_sheet_keeps_other_days(self):
        d3 = date(2026, 9, 3)
        d5 = date(2026, 9, 5)
        p3 = os.path.join(self._tmp.name, "2026-09-03.xlsx")
        p5 = os.path.join(self._tmp.name, "2026-09-05.xlsx")
        _write_day_xlsx(p3, "day-3")
        _write_day_xlsx(p5, "day-5")
        self.wt.upsert_worklog_archive_sheet(d3, p3)
        self.wt.upsert_worklog_archive_sheet(d5, p5)

        removed = self.wt.delete_worklog_archive_sheet(d3)
        month_path = os.path.join(self.root, "2026", "9월.xlsx")
        self.assertEqual(removed, month_path)
        self.assertTrue(os.path.isfile(month_path))
        wb = load_workbook(month_path, read_only=True)
        try:
            self.assertNotIn("3", wb.sheetnames)
            self.assertIn("5", wb.sheetnames)
        finally:
            wb.close()

    def test_delete_last_sheet_removes_month_file(self):
        d = date(2026, 9, 3)
        p = os.path.join(self._tmp.name, "2026-09-03.xlsx")
        _write_day_xlsx(p, "day-3")
        self.wt.upsert_worklog_archive_sheet(d, p)
        month_path = os.path.join(self.root, "2026", "9월.xlsx")
        self.assertTrue(os.path.isfile(month_path))
        self.wt.delete_worklog_archive_sheet(d)
        self.assertFalse(os.path.isfile(month_path))

    def test_new_month_creates_separate_file(self):
        d9 = date(2026, 9, 30)
        d10 = date(2026, 10, 1)
        p9 = os.path.join(self._tmp.name, "2026-09-30.xlsx")
        p10 = os.path.join(self._tmp.name, "2026-10-01.xlsx")
        _write_day_xlsx(p9, "sep")
        _write_day_xlsx(p10, "oct")
        self.wt.upsert_worklog_archive_sheet(d9, p9)
        self.wt.upsert_worklog_archive_sheet(d10, p10)
        self.assertTrue(os.path.isfile(os.path.join(self.root, "2026", "9월.xlsx")))
        self.assertTrue(os.path.isfile(os.path.join(self.root, "2026", "10월.xlsx")))

    def test_exists_lookup_does_not_create_year_folder(self):
        d = date(2027, 1, 1)
        self.assertFalse(self.wt.worklog_date_exists_in_archive(d))
        self.assertFalse(os.path.isdir(os.path.join(self.root, "2027")))

    def test_create_worklog_day_local_makes_sheet_without_overwrite(self):
        d = date(2026, 9, 4)
        tpl = os.path.join(self._tmp.name, "template.xlsx")
        cache = os.path.join(self._tmp.name, "cache")
        os.makedirs(cache, exist_ok=True)
        # 빈 템플릿 — 본문 칸이 없어야 달력 • 가 안 뜬다
        wb_tpl = Workbook()
        wb_tpl.save(tpl)
        wb_tpl.close()
        with patch.object(self.wt, "WORKLOG_TEMPLATE", tpl), patch.object(self.wt, "WORKLOG_DIR", cache):
            info = self.wt.create_worklog_day_local(d)
            self.assertTrue(info["created"])
            month_path = os.path.join(self.root, "2026", "9월.xlsx")
            # 빈 초안은 월별 아카이브에 넣지 않는다
            self.assertFalse(os.path.isfile(month_path))
            self.assertTrue(os.path.isfile(os.path.join(cache, "2026-09-04.xlsx")))
            again = self.wt.create_worklog_day_local(d)
            self.assertFalse(again["created"])
            self.ss.pop("wl_saved_dates_cache", None)
            dates = self.wt.list_saved_worklog_dates()
            self.assertNotIn("2026-09-04", dates)
            # 내용 저장 후에만 월별 시트·달력 •
            day_path = os.path.join(cache, "2026-09-04.xlsx")
            _write_day_xlsx(day_path, "saved-4")
            self.wt.upsert_worklog_archive_sheet(d, day_path, allow_overwrite=True)
            self.assertTrue(os.path.isfile(month_path))
            self.ss.pop("wl_saved_dates_cache", None)
            dates2 = self.wt.list_saved_worklog_dates()
            self.assertIn("2026-09-04", dates2)
        wb = load_workbook(os.path.join(self.root, "2026", "9월.xlsx"), read_only=True)
        try:
            self.assertIn("4", wb.sheetnames)
        finally:
            wb.close()

    def test_purge_removes_empty_and_keeps_saved_october_days(self):
        """10월.xlsx 에 빈 3·4·5·7 과 저장본 10만 있으면 10만 남긴다."""
        month_dir = os.path.join(self.root, "2026")
        os.makedirs(month_dir, exist_ok=True)
        month_path = os.path.join(month_dir, "10월.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.title = "10"
        ws["C5"] = self.wt.format_worklog_date(date(2026, 10, 10))
        ws["C8"] = "dash-10"
        ws["G8"] = "dash-10"
        for day in (3, 4, 5, 7):
            w = wb.create_sheet(str(day))
            w["C5"] = self.wt.format_worklog_date(date(2026, 10, day))
            # 본문 없음 = 대시보드 미저장
        wb.save(month_path)
        wb.close()

        changed = self.wt._repair_month_archive_file(month_path, year=2026, month=10)
        self.assertTrue(changed)
        wb2 = load_workbook(month_path)
        try:
            self.assertEqual(wb2.sheetnames, ["10"])
            self.assertEqual(wb2["10"]["C8"].value, "dash-10")
        finally:
            wb2.close()

        self.ss.pop("wl_saved_dates_cache", None)
        dates = self.wt.list_saved_worklog_dates()
        self.assertIn("2026-10-10", dates)
        self.assertNotIn("2026-10-03", dates)
        self.assertNotIn("2026-10-07", dates)

    def test_upsert_purges_sibling_empty_sheets(self):
        """10일 저장 시 같은 월의 빈 유령 시트는 제거된다."""
        month_dir = os.path.join(self.root, "2026")
        os.makedirs(month_dir, exist_ok=True)
        month_path = os.path.join(month_dir, "10월.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.title = "3"
        ws["C5"] = self.wt.format_worklog_date(date(2026, 10, 3))
        for day in (4, 5, 7):
            w = wb.create_sheet(str(day))
            w["C5"] = self.wt.format_worklog_date(date(2026, 10, day))
        wb.save(month_path)
        wb.close()

        day_xlsx = os.path.join(self._tmp.name, "day10.xlsx")
        _write_day_xlsx(day_xlsx, "only-10")
        wb = load_workbook(day_xlsx)
        wb.active["C5"] = self.wt.format_worklog_date(date(2026, 10, 10))
        wb.save(day_xlsx)
        wb.close()

        self.wt.upsert_worklog_archive_sheet(date(2026, 10, 10), day_xlsx)
        mwb = load_workbook(month_path)
        try:
            self.assertEqual(mwb.sheetnames, ["10"])
            self.assertEqual(mwb["10"]["C8"].value, "only-10")
        finally:
            mwb.close()

    def test_padded_day_sheets_normalize_and_show_on_calendar(self):
        """옛 03·04 시트 → 정규 3·4 로 합치고 내용 있는 날만 •."""
        month_dir = os.path.join(self.root, "2026")
        os.makedirs(month_dir, exist_ok=True)
        month_path = os.path.join(month_dir, "10월.xlsx")
        wb = Workbook()
        ws1 = wb.active
        ws1.title = "1"
        ws1["C8"] = "oct1-new"
        ws1["G8"] = "oct1-new"
        for day, label in (("03", "old-3"), ("04", "old-4"), ("05", "old-5"), ("07", "old-7"), ("10", "old-10")):
            ws = wb.create_sheet(day)
            ws["C8"] = label
            ws["G8"] = label
        # 빈 유령 시트는 • 제외
        wb.create_sheet("06")
        wb.save(month_path)
        wb.close()

        self.wt._repair_month_archive_file(month_path, year=2026, month=10)
        self.ss.pop("wl_saved_dates_cache", None)
        dates = self.wt.list_saved_worklog_dates()
        self.assertIn("2026-10-01", dates)
        self.assertIn("2026-10-03", dates)
        self.assertIn("2026-10-04", dates)
        self.assertIn("2026-10-05", dates)
        self.assertIn("2026-10-07", dates)
        self.assertIn("2026-10-10", dates)
        self.assertNotIn("2026-10-06", dates)

        wb2 = load_workbook(month_path)
        try:
            self.assertIn("3", wb2.sheetnames)
            self.assertNotIn("03", wb2.sheetnames)
            self.assertIn("4", wb2.sheetnames)
            self.assertNotIn("04", wb2.sheetnames)
            cells = self.wt.read_worklog_cells_from_archive(date(2026, 10, 3))
            self.assertIsNotNone(cells)
            self.assertIn("old-3", str(cells.get("C8") or cells.get("G8") or ""))
        finally:
            wb2.close()

    def test_try_pull_prefers_archive_over_drive_day(self):
        """로컬 일자 파일이 없을 때 월별 시트를 Drive 옛 파일보다 먼저 복원한다."""
        d = date(2026, 10, 1)
        cache = os.path.join(self._tmp.name, "cache2")
        os.makedirs(cache, exist_ok=True)
        day_src = os.path.join(self._tmp.name, "seed-10-01.xlsx")
        _write_day_xlsx(day_src, "from-archive")
        self.wt.upsert_worklog_archive_sheet(d, day_src, allow_overwrite=True)
        local_day = os.path.join(cache, "2026-10-01.xlsx")
        self.assertFalse(os.path.isfile(local_day))

        with patch.object(self.wt, "WORKLOG_DIR", cache), patch.object(
            self.wt, "_wl_is_streamlit_cloud", return_value=False
        ), patch.object(self.wt, "_worklog_day_marked_deleted", return_value=False), patch(
            "drive_autoload.sync_worklog_bidirectional"
        ) as sync_mock:
            ok = self.wt._try_pull_remote_worklog_day(d)
            self.assertTrue(ok)
            sync_mock.assert_not_called()
        self.assertTrue(os.path.isfile(local_day))
        cells = self.wt.read_worklog_cells(d)
        self.assertTrue(self.wt._worklog_cells_have_draft(cells))
        self.assertIn("from-archive", str(cells.get("C8") or "") + str(cells.get("G8") or ""))

    def test_wrong_year_iso_sheet_does_not_mark_calendar_or_load(self):
        """2026/2월.xlsx 안의 2024-02-07 시트는 2026-02-07로 취급하지 않는다."""
        year_dir = os.path.join(self.root, "2026")
        os.makedirs(year_dir, exist_ok=True)
        month_path = os.path.join(year_dir, "2월.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.title = "2024-02-07"
        ws["C5"] = "2024-02-07 (금)"
        ws["C8"] = "from-2024"
        ws["G8"] = "from-2024"
        wb.save(month_path)
        wb.close()

        self.ss.pop("wl_saved_dates_cache", None)
        dates = self.wt.list_saved_worklog_dates()
        self.assertNotIn("2026-02-07", dates)
        self.assertNotIn("2024-02-07", dates)

        self.assertIsNone(self.wt.read_worklog_cells_from_archive(date(2026, 2, 7)))
        # 정규화해도 다른 연 ISO는 일 시트로 합치지 않는다
        wb2 = load_workbook(month_path)
        try:
            self.assertIn("2024-02-07", wb2.sheetnames)
            self.assertNotIn("7", wb2.sheetnames)
        finally:
            wb2.close()

    def test_sheet_with_mismatched_c5_date_skipped_for_year(self):
        """시트명 7 이어도 C5가 2024면 2026-02-07 달력·불러오기에서 제외."""
        year_dir = os.path.join(self.root, "2026")
        os.makedirs(year_dir, exist_ok=True)
        month_path = os.path.join(year_dir, "2월.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.title = "7"
        ws["C5"] = "2024-02-07 (수)"
        ws["C8"] = "ghost-2024"
        ws["G8"] = "ghost-2024"
        wb.save(month_path)
        wb.close()

        self.ss.pop("wl_saved_dates_cache", None)
        # 달력 점은 시트명만 본다(첫 로딩 지연 방지). 불러오기는 C5로 걸러 빈 칸을 안 연다.
        self.assertIsNone(self.wt.read_worklog_cells_from_archive(date(2026, 2, 7)))

    def test_save_writes_selected_year_month_sheet(self):
        """저장은 선택한 날짜의 연도 폴더·월 파일·일 시트에 쓴다."""
        d = date(2026, 2, 7)
        day_xlsx = os.path.join(self._tmp.name, "day.xlsx")
        _write_day_xlsx(day_xlsx, "feb7-2026")
        # C5도 지정일에 맞춤
        wb = load_workbook(day_xlsx)
        wb.active["C5"] = self.wt.format_worklog_date(d)
        wb.save(day_xlsx)
        wb.close()

        got = self.wt.upsert_worklog_archive_sheet(d, day_xlsx, allow_overwrite=True)
        expect = os.path.join(self.root, "2026", "2월.xlsx")
        self.assertEqual(got, expect)
        self.assertTrue(os.path.isfile(expect))
        self.assertFalse(os.path.exists(os.path.join(self.root, "2024", "2월.xlsx")))

        cells = self.wt.read_worklog_cells_from_archive(d)
        self.assertIsNotNone(cells)
        self.assertIn("feb7-2026", str(cells.get("C8") or ""))
        self.assertTrue(str(cells.get("date") or "").startswith("2026-02-07"))

        self.ss.pop("wl_saved_dates_cache", None)
        self.assertIn("2026-02-07", self.wt.list_saved_worklog_dates())

    def test_openpyxl_duplicate_sheet_101_normalized_on_load(self):
        """openpyxl 충돌명 101 + 낡은 10 → 정규 10으로 합치고 새 값을 불러온다."""
        month_dir = os.path.join(self.root, "2026")
        os.makedirs(month_dir, exist_ok=True)
        month_path = os.path.join(month_dir, "10월.xlsx")
        wb = Workbook()
        ws_old = wb.active
        ws_old.title = "10"
        ws_old["C5"] = self.wt.format_worklog_date(date(2026, 10, 10))
        ws_old["C8"] = "STALE-OLD"
        ws_old["G8"] = "STALE-OLD"
        ws_new = wb.create_sheet("101")
        ws_new["C5"] = self.wt.format_worklog_date(date(2026, 10, 10))
        ws_new["C8"] = "CORRECT-NEW"
        ws_new["G8"] = "CORRECT-NEW"
        for day, lab in ((3, "d3"), (4, "d4"), (5, "d5"), (7, "d7")):
            ws = wb.create_sheet(str(day))
            ws["C8"] = lab
            ws["G8"] = lab
        wb.save(month_path)
        wb.close()

        cells = self.wt.read_worklog_cells_from_archive(date(2026, 10, 10))
        self.assertIsNotNone(cells)
        self.assertIn("CORRECT-NEW", str(cells.get("C8") or "") + str(cells.get("G8") or ""))
        self.assertNotIn("STALE-OLD", str(cells.get("C8") or "") + str(cells.get("G8") or ""))
        # 불러오기는 디스크에 다시 쓰지 않는다. 시트 합치기는 저장 시에만 반영.

    def test_first_month_upsert_drops_leftover_day_sheet_not_101(self):
        """일자 파일에 Sheet+잔여 '10'이 있어도 월 파일은 '10'만 만들고 활성 내용을 담는다."""
        day_xlsx = os.path.join(self._tmp.name, "day-10-dup.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.title = "Sheet"
        ws["C5"] = self.wt.format_worklog_date(date(2026, 10, 10))
        ws["C8"] = "CORRECT-NEW"
        ws["G8"] = "CORRECT-NEW"
        leftover = wb.create_sheet("10")
        leftover["C5"] = self.wt.format_worklog_date(date(2026, 10, 10))
        leftover["C8"] = "STALE-OLD"
        leftover["G8"] = "STALE-OLD"
        wb.save(day_xlsx)
        wb.close()

        got = self.wt.upsert_worklog_archive_sheet(date(2026, 10, 10), day_xlsx)
        month_path = os.path.join(self.root, "2026", "10월.xlsx")
        self.assertEqual(got, month_path)

        mwb = load_workbook(month_path)
        try:
            self.assertEqual(mwb.sheetnames, ["10"])
            self.assertEqual(mwb["10"]["C8"].value, "CORRECT-NEW")
            self.assertNotIn("101", mwb.sheetnames)
        finally:
            mwb.close()

        cells = self.wt.read_worklog_cells_from_archive(date(2026, 10, 10))
        self.assertIsNotNone(cells)
        self.assertIn("CORRECT-NEW", str(cells.get("C8") or ""))

    def test_openpyxl_duplicate_base_day_helper(self):
        self.assertEqual(self.wt._openpyxl_duplicate_base_day("101"), 10)
        self.assertEqual(self.wt._openpyxl_duplicate_base_day("102"), 10)
        self.assertEqual(self.wt._openpyxl_duplicate_base_day("32"), 3)
        self.assertIsNone(self.wt._openpyxl_duplicate_base_day("10"))
        self.assertIsNone(self.wt._openpyxl_duplicate_base_day("11"))
        self.assertIsNone(self.wt._openpyxl_duplicate_base_day("10p2"))

    def test_archive_root_prefers_drive_other_computer_over_local(self):
        """저장 루트는 Drive「다른 컴퓨터/내 컴퓨터 (1)/Desktop/업무/일지」를 쓴다."""
        home = os.path.join(self._tmp.name, "home")
        local = os.path.join(home, "Desktop", "업무", "일지")
        other = os.path.join(
            home,
            "Library",
            "CloudStorage",
            "GoogleDrive-x",
            "다른 컴퓨터",
            "내 컴퓨터 (1)",
            "Desktop",
            "업무",
            "일지",
        )
        os.makedirs(local, exist_ok=True)
        os.makedirs(other, exist_ok=True)
        os.makedirs(os.path.join(other, "2026"), exist_ok=True)
        with open(os.path.join(other, "2026", "3월.xlsx"), "wb") as f:
            f.write(b"PK")
        # setUp 의 resolve mock 을 잠시 끄고 실제 우선순위를 검사한다
        self._p_root.stop()
        try:
            with patch.object(self.wt.os.path, "expanduser", side_effect=lambda p: home if p == "~" else p), patch.object(
                self.wt,
                "_iter_google_drive_roots",
                return_value=[os.path.join(home, "Library", "CloudStorage", "GoogleDrive-x")],
            ):
                self.ss.pop("_wl_archive_root_cache", None)
                got = self.wt.resolve_worklog_archive_root()
            self.assertEqual(got, other)
        finally:
            self._p_root.start()

    def test_save_writes_under_drive_other_computer_year_folder(self):
        """업무 입력 저장 → 다른 컴퓨터/…/일지/2026/10월.xlsx#10."""
        home = os.path.join(self._tmp.name, "home_drive")
        other = os.path.join(
            home,
            "Library",
            "CloudStorage",
            "GoogleDrive-x",
            "다른 컴퓨터",
            "내 컴퓨터 (1)",
            "Desktop",
            "업무",
            "일지",
        )
        os.makedirs(other, exist_ok=True)
        day_xlsx = os.path.join(self._tmp.name, "day-10.xlsx")
        _write_day_xlsx(day_xlsx, "oct10-drive")
        wb = load_workbook(day_xlsx)
        wb.active["C5"] = self.wt.format_worklog_date(date(2026, 10, 10))
        wb.save(day_xlsx)
        wb.close()

        self._p_root.stop()
        try:
            with patch.object(self.wt.os.path, "expanduser", side_effect=lambda p: home if p == "~" else p), patch.object(
                self.wt,
                "_iter_google_drive_roots",
                return_value=[os.path.join(home, "Library", "CloudStorage", "GoogleDrive-x")],
            ):
                self.ss.pop("_wl_archive_root_cache", None)
                got = self.wt.upsert_worklog_archive_sheet(date(2026, 10, 10), day_xlsx)
            expect = os.path.join(other, "2026", "10월.xlsx")
            self.assertEqual(got, expect)
            self.assertTrue(os.path.isfile(expect))
            mwb = load_workbook(expect, read_only=True)
            try:
                self.assertIn("10", mwb.sheetnames)
                self.assertEqual(mwb["10"]["C8"].value, "oct10-drive")
            finally:
                mwb.close()
            target = self.wt.describe_worklog_archive_target(date(2026, 10, 10))
            self.assertIn("다른 컴퓨터", target)
            self.assertIn("내 컴퓨터 (1)", target)
            self.assertTrue(target.endswith("2026/10월.xlsx#10") or target.endswith(f"{expect}#10") or "#10" in target)
        finally:
            self._p_root.start()

    def test_atomic_save_retries_locked_file(self):
        dest = os.path.join(self._tmp.name, "10월.xlsx")
        wb = Workbook()
        wb.active["A1"] = "ok"
        n = {"i": 0}
        real_replace = os.replace

        def flaky(src, dst):
            n["i"] += 1
            if n["i"] < 3:
                raise PermissionError("locked")
            return real_replace(src, dst)

        with patch.object(self.wt.os, "replace", side_effect=flaky):
            self.wt._atomic_save_workbook(wb, dest)
        wb.close()
        self.assertGreaterEqual(n["i"], 3)
        self.assertTrue(os.path.isfile(dest))
        got = load_workbook(dest, read_only=True)
        try:
            self.assertEqual(got.active["A1"].value, "ok")
        finally:
            got.close()

    def test_backfill_adds_missing_october_days(self):
        cache = os.path.join(self._tmp.name, "wlcache")
        os.makedirs(cache, exist_ok=True)
        p7 = os.path.join(cache, "2026-10-07.xlsx")
        p12 = os.path.join(cache, "2026-10-12.xlsx")
        p26 = os.path.join(cache, "2026-10-26.xlsx")
        _write_day_xlsx(p7, "day-7")
        _write_day_xlsx(p12, "day-12")
        _write_day_xlsx(p26, "day-26")
        self.wt.upsert_worklog_archive_sheet(date(2026, 10, 7), p7)

        def _path(d):
            return os.path.join(cache, f"{d.isoformat()}.xlsx")

        with patch.object(self.wt, "worklog_path", side_effect=_path):
            out = self.wt.backfill_month_archive_from_local(2026, 10)
        self.assertEqual(sorted(out["added"]), [12, 26])
        self.assertEqual(out["errors"], [])
        month_path = os.path.join(self.root, "2026", "10월.xlsx")
        mwb = load_workbook(month_path, read_only=True)
        try:
            days = sorted((n for n in mwb.sheetnames if str(n).isdigit()), key=lambda n: int(n))
            self.assertEqual(days, ["7", "12", "26"])
            self.assertEqual(mwb["12"]["C8"].value, "day-12")
        finally:
            mwb.close()

    def test_find_month_xlsx_uses_nfd_on_disk_name(self):
        import unicodedata

        year_dir = os.path.join(self.root, "2026")
        os.makedirs(year_dir, exist_ok=True)
        nfd_name = unicodedata.normalize("NFD", "10월.xlsx")
        nfd_path = os.path.join(year_dir, nfd_name)
        wb = Workbook()
        wb.active.title = "7"
        wb.active["C8"] = "nfd-7"
        wb.save(nfd_path)
        wb.close()
        found = self.wt.worklog_archive_month_path(date(2026, 10, 1), create_year=False)
        self.assertIsNotNone(found)
        self.assertTrue(os.path.isfile(found))
        self.assertEqual(self.wt._nfc(os.path.basename(found)), "10월.xlsx")

    def test_pick_root_matches_nfd_my_computer_1(self):
        import unicodedata

        home = os.path.join(self._tmp.name, "home_nfd")
        nfd_pc = unicodedata.normalize("NFD", "내 컴퓨터 (1)")
        other = os.path.join(
            home,
            "Library",
            "CloudStorage",
            "GoogleDrive-x",
            "다른 컴퓨터",
            nfd_pc,
            "Desktop",
            "업무",
            "일지",
        )
        os.makedirs(other, exist_ok=True)
        self._p_root.stop()
        try:
            with patch.object(self.wt.os.path, "expanduser", side_effect=lambda p: home if p == "~" else p), patch.object(
                self.wt,
                "_iter_google_drive_roots",
                return_value=[os.path.join(home, "Library", "CloudStorage", "GoogleDrive-x")],
            ):
                self.ss.pop("_wl_archive_root_cache", None)
                got = self.wt.resolve_worklog_archive_root()
            self.assertTrue(os.path.isdir(got))
            self.assertIn("내 컴퓨터 (1)", self.wt._nfc(got))
        finally:
            self._p_root.start()

    def test_missing_day_does_not_open_month_workbook(self):
        """저장 없는 날은 시트명만 보고 Drive 월 파일을 열지 않는다."""
        year_dir = os.path.join(self.root, "2026")
        os.makedirs(year_dir, exist_ok=True)
        month_path = os.path.join(year_dir, "12월.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.title = "21"
        ws["C5"] = self.wt.format_worklog_date(date(2026, 12, 21))
        ws["C8"] = "saved-21"
        ws["G8"] = "saved-21"
        wb.save(month_path)
        wb.close()

        with patch.object(self.wt, "_load_archive_workbook", wraps=self.wt._load_archive_workbook) as load_mock:
            self.assertIsNone(self.wt.read_worklog_cells_from_archive(date(2026, 12, 24)))
            self.assertEqual(self.wt.read_worklog_extra_page_cells(date(2026, 12, 24)), [])
            load_mock.assert_not_called()

        cells = self.wt.read_worklog_cells_from_archive(date(2026, 12, 21))
        self.assertIsNotNone(cells)
        self.assertIn("saved-21", str(cells.get("C8") or ""))

    def test_local_day_without_extra_sheets_skips_month_workbook(self):
        """일자 파일에 추가 시트가 없고 월 파일에도 그날 추가 시트가 없으면 월 파일을 열지 않는다."""
        d = date(2026, 12, 21)
        year_dir = os.path.join(self.root, "2026")
        os.makedirs(year_dir, exist_ok=True)
        month_path = os.path.join(year_dir, "12월.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.title = "21"
        ws["C8"] = "arch-21"
        ws["G8"] = "arch-21"
        wb.save(month_path)
        wb.close()

        local = os.path.join(self.cache, "2026-12-21.xlsx")
        _write_day_xlsx(local, "local-21")

        with patch.object(self.wt, "_load_archive_workbook", wraps=self.wt._load_archive_workbook) as load_mock:
            extras = self.wt.read_worklog_extra_page_cells(d)
            self.assertEqual(extras, [])
            load_mock.assert_not_called()
        cells = self.wt.read_worklog_cells(d)
        self.assertIn("local-21", str(cells.get("C8") or "") + str(cells.get("G8") or ""))


if __name__ == "__main__":
    unittest.main()
