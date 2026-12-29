"""공문 개별발송: 연락처 이름이 거래처 검색에 포함되고 수신메일에 반영."""

import pandas as pd

from datetime import date

from price_increase_tab import (
    _apply_amount_to_items,
    _apply_pct_to_items,
    _items_df_for_editor,
    _increase_mode_is_pct,
    _compute_latest_unit_prices,
    default_increase_price,
    _BODY_CELL_ORDER,
    _DEFAULT_LETTER_PARAS,
    _body_text_to_paras,
    _clean_client_label,
    _norm_client_list,
    _person_key,
    _pi_attach_letter_pdf,
    _plain_mail_intro,
    _strip_letter_body_from_kwargs,
    compose_addrs_from_fields,
    cc_for_plain_mail,
    clients_matching_email,
    exclude_blocked_emails,
    keep_existing_mail_compose,
    filter_letter_client_names,
    hold_letter_preview_fields,
    bulk_custom_extra_attachments,
    bulk_custom_mail_payload,
    bulk_letter_choice_payload,
    bulk_letter_pdf_ready,
    bulk_typed_client_email,
    save_bulk_unregistered_emails,
    join_recipient_emails,
    merge_keep_manual_emails,
    remove_email_addr,
    list_clients_for_letter,
    list_clients_for_staff,
    list_mail_contact_names,
    lookup_email_with_meta,
    lookup_emails_for_clients,
    resolve_sales_client_name,
)


def test_clean_client_label_strips_csv_quotes():
    assert _clean_client_label("'김온전'") == "김온전"
    assert _clean_client_label('"디아이지에어가스(주)"') == "디아이지에어가스(주)"
    assert _norm_client_list(["'김온전'", '"김온전"']) == ["김온전"]


def test_pct_increase_matches_base_times_rate():
    assert _increase_mode_is_pct("퍼센테이지(%)") is True
    assert _increase_mode_is_pct("인상금액(원)") is False
    assert default_increase_price(225.0, 10.0) == 247.5
    assert default_increase_price(22000.0, 10.0) == 24200.0
    rows = [
        {"선택": True, "품목명": "N2 (kg, Bulk)", "기존단가": 225.0, "인상적용단가": 225.0},
        {"선택": True, "품목명": "CO2", "기존단가": 22000.0, "인상적용단가": 22000.0},
        {"선택": False, "품목명": "skip", "기존단가": 100.0, "인상적용단가": 100.0},
    ]
    out = _apply_pct_to_items(rows, 10.0, only_selected=True)
    assert out[0]["인상적용단가"] == 247.5
    assert out[1]["인상적용단가"] == 24200.0
    assert out[2]["인상적용단가"] == 100.0
    amt = _apply_amount_to_items(rows, 10.0, only_selected=True)
    assert amt[0]["인상적용단가"] == 235.0


def test_person_key_strips_titles():
    assert _person_key("김도엽이사님") == _person_key("김도엽이사")
    assert _person_key("김도엽이사님") == "김도엽"
    assert _person_key("김영환 과장") == "김영환"


def test_letter_options_include_contact_names():
    sales = pd.DataFrame(
        {
            "담당자": ["김명현", "김명현"],
            "거래처": ["국제산업가스", "금정종합가스"],
        }
    )
    mail = pd.DataFrame(
        {
            "거래처": ["김도엽이사님", "김명현이사", "국제산업가스"],
            "이메일": ["doyeob@hanmail.net", "kimmh2580@gmail.com", "a@b.com"],
        }
    )
    staff_only = list_clients_for_staff(sales, "전체")
    assert "김도엽이사님" not in staff_only
    opts = list_clients_for_letter(sales, "전체", mail)
    assert "국제산업가스" in opts
    assert "김도엽이사님" in opts
    assert "김명현이사" in opts
    scoped = list_clients_for_letter(sales, "김명현", mail)
    assert scoped == ["국제산업가스", "금정종합가스"]


def test_racool_alias_maps_to_sales_name_and_prices():
    """연락처 '라쿨'은 상단 검색과 같은 매출 정식명으로 맞추고 품목이 나와야 한다."""
    sales = pd.DataFrame(
        {
            "담당자": ["김명현", "김명현", "김명현"],
            "거래처": ["라쿨 주식회사(구.신정우)"] * 3,
            "품목명": ["N2", "O2", "Ar"],
            "단가": [100.0, 200.0, 300.0],
            "출고량": [10.0, 5.0, 1.0],
            "매출일": ["2026-11-01", "2026-11-02", "2026-11-03"],
        }
    )
    mail = pd.DataFrame(
        {
            "거래처": ["라쿨", "라쿨주식회사(구.신정우)", "김도엽이사님"],
            "이메일": ["jwko@racool.co.kr", "kskim@racool.co.kr", "a@b.com"],
        }
    )
    assert resolve_sales_client_name("라쿨", sales) == "라쿨 주식회사(구.신정우)"
    assert resolve_sales_client_name("라쿨주식회사(구.신정우)", sales) == "라쿨 주식회사(구.신정우)"
    opts = list_clients_for_letter(sales, "전체", mail)
    assert "라쿨 주식회사(구.신정우)" in opts
    assert "라쿨" not in opts
    assert "라쿨주식회사(구.신정우)" not in opts
    prices = _compute_latest_unit_prices(sales, "라쿨")
    assert set(prices["품목명"]) == {"N2", "O2", "Ar"}


def test_six_month_avg_follows_latest_sales_not_old_item():
    """품목 마지막 매출이 오래돼도 직전 6개월은 매출 최근일 기준이다."""
    import price_increase_tab as m

    sales = pd.DataFrame(
        {
            "거래처": ["하이레이저"] * 4 + ["다른회사"],
            "품목명": [
                "N2 (LGC, 175L, 고압용)",
                "N2 (LGC, 175L, 고압용)",
                "Ar (일반)",
                "O2 (LGC, 175L)",
                "N2 (LGC, 175L)",
            ],
            "단가": [25000, 25000, 17710, 63800, 35000],
            "출고량": [500, 55, 6, 12, 30],
            "매출일": [
                "2020-10-01",
                "2021-03-17",
                "2026-12-08",
                "2026-11-01",
                "2026-12-01",
            ],
        }
    )
    prices = m._compute_latest_unit_prices(sales, "하이레이저")
    by_name = {row["품목명"]: row for _, row in prices.iterrows()}
    assert by_name["N2 (LGC, 175L, 고압용)"]["기존단가"] == 25000
    assert by_name["N2 (LGC, 175L, 고압용)"]["월평균사용량"] == 0
    assert by_name["Ar (일반)"]["월평균사용량"] == round(6 / 6.0, 1)
    assert by_name["O2 (LGC, 175L)"]["월평균사용량"] == round(12 / 6.0, 1)
    other = m._compute_latest_unit_prices(sales, "다른회사")
    assert float(other.iloc[0]["월평균사용량"]) == round(30 / 6.0, 1)


def test_lookup_fills_email_for_title_variants():
    mail = pd.DataFrame(
        {
            "거래처": ["김도엽이사님", "김영환 과장"],
            "이메일": ["doyeob@hanmail.net", "01091910367@naver.com"],
        }
    )
    em, matched = lookup_email_with_meta("김도엽이사님", mail)
    assert em == "doyeob@hanmail.net"
    assert matched == "김도엽이사님"
    em2, matched2 = lookup_email_with_meta("김도엽이사", mail)
    assert em2 == "doyeob@hanmail.net"
    assert "김도엽" in matched2
    em3, _ = lookup_email_with_meta("김영환과장", mail)
    assert em3 == "01091910367@naver.com"
    quoted = pd.DataFrame({"거래처": ["'가람플랜트'"], "이메일": ["kim@g.com"]})
    em4, as4 = lookup_email_with_meta("가람플랜트", quoted)
    assert em4 == "kim@g.com"
    assert as4 == "가람플랜트"


def test_mail_contact_names_skips_empty():
    mail = pd.DataFrame({"거래처": ["김도엽이사님", "", "nan"], "이메일": ["a@b.com", "c@d.com", "e@f.com"]})
    assert list_mail_contact_names(mail) == ["김도엽이사님"]


def test_join_and_lookup_multiple_clients():
    assert join_recipient_emails(["a@b.com", "a@b.com", "c@d.com"]) == "a@b.com, c@d.com"
    assert _norm_client_list(["김도엽이사님", "김도엽이사님", " 국제산업가스 "]) == [
        "김도엽이사님",
        "국제산업가스",
    ]
    mail = pd.DataFrame(
        {
            "거래처": ["김도엽이사님", "국제산업가스", "메일없음"],
            "이메일": ["doyeob@hanmail.net", "a@b.com", ""],
        }
    )
    joined, matched, missing = lookup_emails_for_clients(
        ["김도엽이사", "국제산업가스", "없는곳"], mail
    )
    assert joined == "doyeob@hanmail.net, a@b.com"
    assert "김도엽이사님" in matched
    assert "없는곳" in missing


def test_strip_letter_body_from_attachment_kwargs():
    paras = _body_text_to_paras(_DEFAULT_LETTER_PARAS["C16"] + "\n다음줄")
    assert any(str(paras.get(c) or "").strip() for c in _BODY_CELL_ORDER)
    out = _strip_letter_body_from_kwargs(
        {"letter_paras": paras, "body": "메일본문", "items": [{"품목명": "CO2"}]}
    )
    assert out["body"] == ""
    assert out["items"] == [{"품목명": "CO2"}]
    assert all(str(out["letter_paras"].get(c) or "") == "" for c in _BODY_CELL_ORDER)
    assert str(out["letter_paras"].get("C35") or "").strip()


def test_filter_letter_client_names_keeps_list_small():
    names = ["국제산업가스", "금정종합가스", "김도엽이사님", "김명현이사", "김영환 과장"]
    hits = filter_letter_client_names(names, "김도엽이사", exclude=[], limit=12)
    assert hits == ["김도엽이사님"]
    hits2 = filter_letter_client_names(names, "김", exclude=["김도엽이사님"], limit=12)
    assert "김도엽이사님" not in hits2
    assert "김명현이사" in hits2
    assert filter_letter_client_names(names, "", exclude=[], limit=12) == []
    similar = filter_letter_client_names(
        ["가람플랜트", "국제산업가스", "금정종합가스"], "가람", exclude=[], limit=12
    )
    assert similar[0] == "가람플랜트"


def test_plain_mail_skips_letter_pdf():
    assert _pi_attach_letter_pdf(True) is True
    assert _pi_attach_letter_pdf(False) is False
    assert _plain_mail_intro("김도엽이사님") == "김도엽이사님 귀중\n\n"
    assert _plain_mail_intro("") == ""


def test_exclude_blocked_auto_email_keeps_manual():
    assert exclude_blocked_emails("a@x.com, b@y.com", ["a@x.com"]) == "b@y.com"
    assert exclude_blocked_emails("a@x.com", ["A@x.com"]) == ""
    assert exclude_blocked_emails("a@x.com, b@y.com", []) == "a@x.com, b@y.com"
    merged = merge_keep_manual_emails("a@x.com", "b@y.com", "b@y.com")
    assert exclude_blocked_emails(merged, ["b@y.com"]) == "a@x.com"


def test_remove_email_updates_compose_join():
    left = remove_email_addr("3023526@gmail.com, ecount@ecounterp.com", "ecount@ecounterp.com")
    assert left == "3023526@gmail.com"
    to_addr, cc_addr = compose_addrs_from_fields(left, "3023526@gmail.com")
    assert to_addr == "3023526@gmail.com"
    assert cc_addr == "3023526@gmail.com"


def test_compose_follows_typed_to_and_cc():
    to_addr, cc_addr = compose_addrs_from_fields(
        "3023526@gmail.com, 3023526@gmail.com",
        "cc@x.com, other@y.com",
    )
    assert to_addr == "3023526@gmail.com"
    assert cc_addr == "cc@x.com, other@y.com"
    to2, cc2 = compose_addrs_from_fields("3033526@gmail.com", "")
    assert to2 == "3033526@gmail.com"
    assert cc2 == ""


def test_cc_only_for_plain_mail():
    assert cc_for_plain_mail("a@b.com", attach_letter=True) == ""
    assert cc_for_plain_mail("a@b.com", attach_letter=False) == "a@b.com"
    assert cc_for_plain_mail("  ", attach_letter=False) == ""


def test_remove_email_addr_and_matching_clients():
    assert remove_email_addr("a@x.com, b@y.com", "a@x.com") == "b@y.com"
    assert remove_email_addr("a@x.com", "A@x.com") == ""
    assert remove_email_addr("a@x.com, b@y.com", "") == "a@x.com, b@y.com"
    mail = pd.DataFrame(
        {"거래처": ["가람플랜트", "남효윤"], "이메일": ["a@x.com", "b@y.com"]}
    )
    assert clients_matching_email(["가람플랜트", "남효윤"], mail, "a@x.com") == [
        "가람플랜트"
    ]
    assert clients_matching_email(["가람플랜트"], mail, "other@z.com") == []


def test_merge_manual_and_client_emails_both_ways():
    assert merge_keep_manual_emails("a@x.com", "", "b@y.com") == "a@x.com, b@y.com"
    assert merge_keep_manual_emails("b@y.com", "b@y.com", "b@y.com, c@z.com") == "b@y.com, c@z.com"
    assert merge_keep_manual_emails("b@y.com, a@x.com", "b@y.com", "b@y.com") == "b@y.com, a@x.com"
    assert merge_keep_manual_emails("b@y.com, a@x.com", "b@y.com", "") == "a@x.com"
    assert merge_keep_manual_emails("b@y.com, a@x.com", "b@y.com", "c@z.com") == "a@x.com, c@z.com"
    assert merge_keep_manual_emails("a@x.com, a@x.com", "", "a@x.com") == "a@x.com"


def test_typed_addr_source_keeps_enter_value_after_form_clear():
    from unittest import mock

    import price_increase_tab as m

    ss = {"pi_to_add": "", "pi_cc_add": "", "pi_to_add_commit": "", "pi_cc_add_commit": ""}
    with mock.patch.object(m.st, "session_state", ss):
        assert m._typed_addr_source("pi_to_add", "recv@mail.com") == "recv@mail.com"
        assert m._typed_addr_source("pi_cc_add", "cc@mail.com") == "cc@mail.com"
    ss["pi_cc_add"] = ""
    ss["pi_cc_add_commit"] = "cc@mail.com"
    with mock.patch.object(m.st, "session_state", ss):
        assert m._typed_addr_source("pi_cc_add", "") == "cc@mail.com"


def test_take_typed_addrs_updates_to_and_cc_separately():
    from unittest import mock

    import price_increase_tab as m

    ss = {
        "pi_single_email": "to@x.com",
        "pi_single_cc": "",
        "pi_mail_draft": {"to": "to@x.com", "cc": ""},
    }
    with mock.patch.object(m.st, "session_state", ss):
        assert m._take_typed_addrs("cc@y.com", "pi_single_cc") is True
        assert ss["pi_single_cc"] == "cc@y.com"
        assert ss["pi_mail_draft"]["cc"] == "cc@y.com"
        assert ss["pi_mail_draft"]["to"] == "to@x.com"
        assert ss["pi_mail_compose_cc_view"] == "cc@y.com"
        assert m._take_typed_addrs("to2@x.com", "pi_single_email") is True
        assert ss["pi_single_email"] == "to@x.com, to2@x.com"
        assert ss["pi_mail_draft"]["cc"] == "cc@y.com"


def test_mail_ipad_css_portrait_stacks_landscape_keeps_row():
    from pathlib import Path

    src = Path(__file__).resolve().parent.joinpath("price_increase_tab.py").read_text(
        encoding="utf-8"
    )
    assert "@media (max-width:1180px) and (orientation:portrait)" in src
    assert "@media (min-width:851px) and (max-width:1180px) and (orientation:landscape)" in src
    assert "st-key-pi_mail_inline_send" in src


def test_finish_mail_send_stays_on_compose():
    from unittest import mock

    import price_increase_tab as m

    ss = {
        "pi_left_mode": "mail",
        "pi_left_opened": True,
        "pi_mail_draft": {"to": "a@b.com"},
    }
    with mock.patch.object(m.st, "session_state", ss), mock.patch.object(
        m, "_pi_rerun_mail_fragment"
    ) as rerun_mail:
        m._finish_pi_mail_send(ok=True, msg="발송 완료", to_addr="a@b.com")
        assert ss["pi_left_mode"] == "mail"
        assert ss["pi_keep_mail_after_send"] is True
        assert ss["pi_send_flash"]["ok"] is True
        rerun_mail.assert_called_once()
        assert m._pi_consume_left_nav_block() is True
        ss["pi_left_mode"] = "summary"
        m._ensure_mail_compose_first_screen({})
        assert ss["pi_left_mode"] == "mail"
        assert m._pi_consume_left_nav_block() is False


def test_seed_compose_widgets_restores_after_preview():
    from unittest import mock

    import price_increase_tab as m

    ss = {
        "pi_mail_draft": {
            "subject": "[신일가스] 가스가격 조정의 건",
            "body": "미리보기 전에 쓴 본문",
            "to": "a@b.com",
        },
        "pi_mail_compose_subject": "",
        "pi_mail_compose_body": "",
        "pi_mail_text_edited": True,
    }
    with mock.patch.object(m.st, "session_state", ss):
        assert m._mail_compose_in_progress() is True
        m._pi_seed_compose_widgets_from_draft()
    assert ss["pi_mail_compose_subject"] == "[신일가스] 가스가격 조정의 건"
    assert ss["pi_mail_compose_body"] == "미리보기 전에 쓴 본문"
    src = open("price_increase_tab.py", encoding="utf-8").read()
    left = src.split("def _render_pi_left_panel", 1)[1].split("\ndef ", 1)[0]
    assert "if do_preview:" in left
    assert left.split("if do_preview:", 1)[1].split("if do_send:", 1)[0].count("_remember_mail_compose_text()") >= 1
    assert left.split("if do_send:", 1)[1].split("if do_summary:", 1)[0].count("_remember_mail_compose_text()") >= 1


def test_remember_mail_compose_text_keeps_subject_and_body():
    import os
    import tempfile
    from unittest import mock

    import price_increase_tab as m

    path = os.path.join(tempfile.mkdtemp(), "compose_live.json")
    ss = {
        "pi_mail_draft": {"subject": "옛 제목", "body": "옛 본문", "to": "a@b.com"},
        "pi_mail_compose_subject": "방문 안내",
        "pi_mail_compose_body": "내일 오전 미팅입니다.",
    }
    with mock.patch.object(m, "PI_COMPOSE_LIVE", path), mock.patch.object(m.st, "session_state", ss):
        m._remember_mail_compose_text()
        assert ss["pi_mail_draft"]["subject"] == "방문 안내"
        assert ss["pi_mail_draft"]["body"] == "내일 오전 미팅입니다."
        assert ss["pi_mail_draft"]["to"] == "a@b.com"
        assert ss["pi_mail_text_edited"] is True
        assert m._mail_compose_in_progress() is True
        ss.pop("pi_mail_compose_subject")
        ss.pop("pi_mail_compose_body")
        assert m._mail_compose_in_progress() is True


def test_compose_live_survives_reload():
    import os
    import tempfile
    from unittest import mock

    import price_increase_tab as m

    folder = tempfile.mkdtemp()
    path = os.path.join(folder, "compose_live.json")
    m.save_compose_live(
        {"subject": "제품가격 조정의 건", "body": "내일 방문합니다.", "to": "a@b.com", "cc": "", "client": "경민"},
        path,
    )
    loaded = m.load_compose_live(path)
    assert loaded["subject"] == "제품가격 조정의 건"
    assert loaded["body"] == "내일 방문합니다."
    ss = {}
    with mock.patch.object(m, "PI_COMPOSE_LIVE", path), mock.patch.object(m.st, "session_state", ss):
        m._restore_compose_live()
        assert ss["pi_mail_compose_subject"] == "제품가격 조정의 건"
        assert ss["pi_mail_compose_body"] == "내일 방문합니다."
        assert ss["pi_mail_draft"]["subject"] == "제품가격 조정의 건"
        m._restore_compose_live()
        ss["pi_mail_compose_subject"] = "수정한 제목"
        m._restore_compose_live()
        assert ss["pi_mail_compose_subject"] == "수정한 제목"
    m.clear_compose_live(path)
    assert m.load_compose_live(path) == {}


def test_hold_edit_keeps_later_final_body():
    import price_increase_tab as m

    short = "수신: 관련부서\n발신: 신일가스 영업팀"
    final = (
        "수신: [거래처명] [담당자 성함/직함] 님\n"
        "발신: 신일가스 영업팀 김혁수 과장\n\n"
        "항상 당사를 믿고 아낌없는 성원을 보내주시는 귀사의 무궁한 발전을 기원합니다.\n"
        "감사합니다."
    )
    assert m._pi_hold_edit_body(
        short + "\n\n" + m.PI_MAIL_SIGNATURE,
        hold_id="hold1",
        subject="[신일가스] 제품가격 조정의 건",
        client="대영가스상사",
        live={"hold_id": "hold1", "subject": "[신일가스] 제품가격 조정의 건", "client": "대영가스상사", "body": final},
    ) == final
    assert m._pi_hold_edit_body(
        final,
        hold_id="hold1",
        subject="[신일가스] 제품가격 조정의 건",
        client="대영가스상사",
        live={"hold_id": "hold1", "body": short},
    ) == final
    assert m._pi_hold_edit_body(
        short,
        hold_id="hold1",
        subject="[신일가스] 제품가격 조정의 건",
        client="대영가스상사",
        live={"hold_id": "other", "subject": "다른 메일", "client": "다른곳", "body": final},
    ) == short


def test_hold_edit_opens_in_mail_compose():
    import os
    import tempfile
    from unittest import mock

    import price_increase_tab as m

    folder = tempfile.mkdtemp()
    path = os.path.join(folder, "compose_live.json")
    ss = {
        "pi_hold_edit_pending": {
            "id": "hold1",
            "subject": "[신일가스] 단가조정의 건",
            "body": "고칠 본문",
            "to": "nksteel@hanmail.net",
            "cc": "",
            "client": "신일가스",
            "attach_letter": True,
            "letter_kwargs": {
                "client": "신일가스",
                "title": "제품가격 조정의 건",
                "items": [{"선택": True, "품목명": "N2", "기존단가": 100, "인상적용단가": 120}],
                "letter_paras": {
                    "C16": "1. 감사",
                    "C18": "2. 안내",
                    "C19": "3. 조정",
                    "C21": "4. 부탁",
                },
            },
        }
    }
    with mock.patch.object(m, "PI_COMPOSE_LIVE", path), mock.patch.object(m.st, "session_state", ss):
        m._consume_hold_edit_open()
    assert ss["pi_mail_compose_subject"] == "[신일가스] 단가조정의 건"
    assert ss["pi_mail_compose_body"] == "고칠 본문"
    assert ss["pi_hold_editing_id"] == "hold1"
    assert ss["pi_mail_draft"]["hold_id"] == "hold1"
    assert ss["pi_single_email"] == "nksteel@hanmail.net"
    assert ss["pi_single_clients"] == ["신일가스"]
    assert ss["pi_hold_open_mail_tab"] is True
    assert "pi_fresh_mail" not in ss
    restore = ss["pi_hold_letter_restore"]
    assert restore["items"][0]["인상적용단가"] == 120
    assert "3. 조정" in restore["letter_body"]
    with mock.patch.object(m.st, "session_state", ss):
        m._apply_hold_letter_restore(
            client="신일가스",
            body_key="pi_letter_body_신일가스",
            items_key="pi_items_신일가스",
        )
    assert ss["pi_items_신일가스"][0]["인상적용단가"] == 120
    assert "3. 조정" in ss["pi_letter_body_신일가스"]
    assert ss["pi_single_title"] == "제품가격 조정의 건"
    assert ss.get("pi_hold_title_freeform") is True
    assert "3. 조정" in str(ss.get("pi_hold_letter_body_pending") or ss.get("pi_letter_body_신일가스") or "")
    assert "def _pi_click_inner_tab" in open("price_increase_tab.py", encoding="utf-8").read()
    assert ss["pi_hold_open_mail_tab"] is True
    assert "pi_hold_edit_pending" not in ss


def test_second_hold_edit_replaces_the_open_mail():
    """이미 연 임시저장이 있어도 다른 메일을 고르면 그 내용으로 바뀐다."""
    import os
    import tempfile
    from unittest import mock

    import price_increase_tab as m

    folder = tempfile.mkdtemp()
    path = os.path.join(folder, "compose_live.json")
    ss = {
        "pi_hold_editing_id": "hold1",
        "pi_mail_compose_subject": "첫번째",
        "pi_mail_compose_body": "첫번째 본문",
        "pi_single_email": "a@hanmail.net",
        "pi_single_clients": ["첫번째거래처"],
        "pi_mail_draft": {
            "hold_id": "hold1",
            "subject": "첫번째",
            "body": "첫번째 본문",
            "client": "첫번째거래처",
        },
        "pi_hold_edit_pending": {
            "id": "hold2",
            "subject": "[신일가스] 두번째",
            "body": "두번째 본문",
            "to": "b@hanmail.net",
            "cc": "",
            "client": "다른거래처",
            "attach_letter": False,
        },
    }
    with mock.patch.object(m, "PI_COMPOSE_LIVE", path), mock.patch.object(m.st, "session_state", ss):
        m._consume_hold_edit_open()
    assert ss["pi_hold_editing_id"] == "hold2"
    assert ss["pi_mail_compose_subject"] == "[신일가스] 두번째"
    assert ss["pi_mail_compose_body"] == "두번째 본문"
    assert ss["pi_mail_draft"]["hold_id"] == "hold2"
    assert ss["pi_single_email"] == "b@hanmail.net"
    assert ss["pi_single_clients"] == ["다른거래처"]
    assert ss["pi_hold_open_mail_tab"] is True
    assert "pi_hold_edit_pending" not in ss


def test_hold_edit_reruns_mail_fragment_not_whole_app():
    from unittest import mock

    import price_increase_tab as m

    ctx = mock.Mock()
    ctx.query_string = ""
    ctx.page_script_hash = "abc"
    ctx.cached_message_hashes = frozenset()
    ctx.context_info = None
    ctx.fragment_storage._parent_by_id = {"child": "mail-tab"}
    ctx.script_requests = mock.Mock()
    thread = mock.Mock()
    thread.fragment_id = "child"
    with (
        mock.patch(
            "streamlit.runtime.scriptrunner.get_script_run_ctx",
            return_value=ctx,
        ),
        mock.patch(
            "streamlit.runtime.scriptrunner_utils.script_run_context.ThreadState.get",
            return_value=thread,
        ),
        mock.patch.object(m.st, "empty"),
        mock.patch.object(m, "_pi_click_session_button") as click,
    ):
        m._pi_rerun_mail_fragment()
    ctx.script_requests.request_rerun.assert_called_once()
    data = ctx.script_requests.request_rerun.call_args.args[0]
    assert data.fragment_id_queue == ["mail-tab"]
    assert data.is_fragment_scoped_rerun is True
    click.assert_not_called()


def test_hold_letter_restore_ignores_client_alias_while_editing():
    """대진에스아이 등 표기가 달라도 수정 중이면 공문 본문을 넣는다."""
    from unittest import mock

    import price_increase_tab as m

    ss = {
        "pi_hold_editing_id": "hold-dae",
        "pi_hold_letter_restore": {
            "client": "대진에스아이",
            "title": "제품가격 조정의 건",
            "doc_no": "신일(1)-2611-0024",
            "contact": "010-8475-3526",
            "letter_body": "1. 귀사의 일익 번창\n\n2. 공급가격 조정",
            "items": [{"선택": True, "품목명": "N2", "기존단가": 1, "인상적용단가": 2}],
            "attach_letter": True,
            "include_price": True,
        },
    }
    with mock.patch.object(m.st, "session_state", ss):
        m._apply_hold_letter_restore(
            client="대진에스에이",
            body_key="pi_letter_body_대진에스에이",
            items_key="pi_items_대진에스에이",
        )
    assert ss["pi_single_title"] == "제품가격 조정의 건"
    assert ss["pi_letter_doc_no"] == "신일(1)-2611-0024"
    assert "공급가격 조정" in ss["pi_letter_body_대진에스에이"]
    assert "공급가격 조정" in ss["pi_hold_letter_body_pending"]
    assert ss["pi_hold_title_freeform"] is True
    assert "pi_hold_letter_restore" not in ss


def test_letter_title_select_allows_typed_custom_title():
    """공문 입력 제목은 양식 선택뿐 아니라 직접 기입도 된다."""
    src = open("price_increase_tab.py", encoding="utf-8").read()
    assert "accept_new_options=True" in src
    form_fn = src[src.index("def _render_pi_right_letter_form") : src.index("def render_price_increase_tab")]
    assert "accept_new_options=True" in form_fn
    assert "_pi_set_single_title(str(picked).strip())" in form_fn
    assert "직접 입력하세요" in form_fn


def test_hold_restore_uses_mail_body_when_letter_kwargs_empty():
    """에스앤케이처럼 첨부 off로 저장된 건도 메일 본문·제목으로 공문을 복원한다."""
    from price_increase_tab import _pi_hold_letter_restore_payload

    payload = _pi_hold_letter_restore_payload(
        {
            "client": "에스앤케이.",
            "subject": "[신일가스] 가스가격 조정의 건",
            "body": "1. 귀사의 일익 번창하심을 기원하며.\n\n2. 공급가격을 조정하고자 하오니.",
            "attach_letter": False,
            "letter_kwargs": {},
        }
    )
    assert payload["attach_letter"] is True
    assert payload["title"] == "가스가격 조정의 건"
    assert "공급가격을 조정" in payload["letter_body"]
    assert "def _pi_set_single_title" in open("price_increase_tab.py", encoding="utf-8").read()
    assert "def _pi_consume_pending_single_title" in open(
        "price_increase_tab.py", encoding="utf-8"
    ).read()
    hold = open("price_increase_tab.py", encoding="utf-8").read().split(
        "elif do_hold", 1
    )[1].split("elif do_cancel", 1)[0]
    assert "letter_kwargs=letter_kwargs," in hold
    assert "letter_kwargs if attach_letter else {}" not in hold


def test_blt_and_snk_are_not_merged():
    """비엘티(구.에스앤케이)와 에스앤케이는 다른 회사 — 검색·resolve로 합치지 않는다."""
    import pandas as pd

    from price_increase_tab import (
        _compute_latest_unit_prices,
        list_clients_for_letter,
        resolve_sales_client_name,
    )

    sales = pd.DataFrame(
        {
            "거래처": ["비엘티(구.에스앤케이)"] * 2 + ["에스앤케이."] * 2,
            "품목명": ["N2", "Ar", "CO2", "O2"],
            "단가": [100, 200, 80, 50],
            "출고량": [10, 5, 3, 1],
            "매출일": ["2026-01-01"] * 4,
        }
    )
    mail = pd.DataFrame(
        {
            "거래처": ["에스앤케이.", "비엘티(구.에스앤케이)"],
            "이메일": ["snk1858@naver.com", "blt@example.com"],
        }
    )
    assert resolve_sales_client_name("에스앤케이.", sales) == "에스앤케이."
    # 끝점만 다른 같은 표기는 stem으로 매출명에 맞출 수 있다
    assert resolve_sales_client_name("에스앤케이", sales) == "에스앤케이."
    assert resolve_sales_client_name("비엘티(구.에스앤케이)", sales) == "비엘티(구.에스앤케이)"
    # 괄호 구표기로 에스앤케이 → 비엘티로 합치지 않는다
    assert resolve_sales_client_name("에스앤케이.", sales) != "비엘티(구.에스앤케이)"
    opts = list_clients_for_letter(sales, "전체", mail)
    assert "에스앤케이." in opts
    assert "비엘티(구.에스앤케이)" in opts
    snk_prices = _compute_latest_unit_prices(sales, "에스앤케이.")
    blt_prices = _compute_latest_unit_prices(sales, "비엘티(구.에스앤케이)")
    assert set(snk_prices["품목명"]) == {"CO2", "O2"}
    assert set(blt_prices["품목명"]) == {"N2", "Ar"}


def test_update_hold_mail_replaces_same_row():
    import os
    import tempfile

    from price_increase_tab import append_hold_mail, load_hold_mail, update_hold_mail

    folder = tempfile.mkdtemp()
    path = os.path.join(folder, "hold_mail.json")
    saved = append_hold_mail(
        {
            "to": "nksteel@hanmail.net",
            "cc": "",
            "subject": "[신일가스] 단가조정의 건",
            "body": "이전 본문",
            "client": "신일가스",
            "letter_kwargs": {"title": "단가조정의 건"},
            "send": True,
        },
        path,
    )
    other = append_hold_mail(
        {"to": "djsy7615@naver.com", "subject": "다른 메일", "body": "유지", "send": True},
        path,
    )
    updated = update_hold_mail(
        saved["id"],
        {"subject": "[신일가스] 가격인상 조정의 건", "body": "고친 본문", "to": "nksteel@hanmail.net", "cc": "a@b.com"},
        path,
    )
    rows = load_hold_mail(path)
    assert updated is not None
    assert updated["id"] == saved["id"]
    assert len(rows) == 2
    assert rows[0]["id"] == saved["id"]
    assert rows[0]["subject"] == "[신일가스] 가격인상 조정의 건"
    assert rows[0]["body"] == "고친 본문"
    assert rows[0]["cc"] == "a@b.com"
    assert rows[0]["letter_kwargs"]["title"] == "단가조정의 건"
    assert rows[0]["ts"] != saved["ts"]
    assert rows[1]["id"] == other["id"]
    assert rows[1]["body"] == "유지"
    assert update_hold_mail("없는id", {"subject": "x"}, path) is None


def test_smtp_send_timeout_covers_large_hold_attachment():
    from price_increase_tab import _smtp_send_timeout

    small = _smtp_send_timeout(b"pdf", [])
    big = _smtp_send_timeout(b"pdf", [("기사.pdf", b"x" * (5 * 1024 * 1024))])
    assert small >= 60
    assert big > small
    assert big >= 180


def test_hold_extra_files_survive_resave_and_reopen():
    """수정 중 붙인 첨부는 다시 임시저장한 뒤에도 같은 메일에 남는다."""
    import os
    import tempfile
    from unittest import mock

    import price_increase_tab as m

    folder = tempfile.mkdtemp()
    path = os.path.join(folder, "hold_mail.json")
    first, updated = m.save_compose_hold(
        subject="[신일가스] 첨부",
        body="본문",
        to="a@hanmail.net",
        client="엠제이쿼츠",
        extra_files=[("견적서.pdf", b"%PDF-keep")],
        path=path,
    )
    assert updated is False
    assert m.load_hold_extra_files(first, path) == [("견적서.pdf", b"%PDF-keep")]

    again, updated = m.save_compose_hold(
        edit_id=first["id"],
        subject="[신일가스] 첨부 수정",
        body="고친 본문",
        to="a@hanmail.net",
        client="엠제이쿼츠",
        extra_files=m.load_hold_extra_files(first, path),
        path=path,
    )
    assert updated is True
    assert again["id"] == first["id"]
    assert m.load_hold_extra_files(again, path) == [("견적서.pdf", b"%PDF-keep")]

    kept_only, updated = m.save_compose_hold(
        edit_id=first["id"],
        subject="[신일가스] 첨부 유지",
        body="본문만 고침",
        to="a@hanmail.net",
        client="엠제이쿼츠",
        path=path,
    )
    assert updated is True
    assert m.load_hold_extra_files(kept_only, path) == [("견적서.pdf", b"%PDF-keep")]

    ss = {
        "pi_hold_extra_kept": [{"name": "견적서.pdf", "data": b"%PDF-keep"}],
        "pi_mail_extra_files": [],
    }
    with mock.patch.object(m.st, "session_state", ss):
        assert m._pi_compose_extra_attachments() == [("견적서.pdf", b"%PDF-keep")]

    live = os.path.join(folder, "compose_live.json")
    ss = {
        "pi_hold_edit_pending": {
            "id": first["id"],
            "subject": "[신일가스] 첨부 유지",
            "body": "본문만 고침",
            "to": "a@hanmail.net",
            "client": "엠제이쿼츠",
            "attach_letter": False,
            "extra_files": kept_only.get("extra_files"),
        }
    }
    with (
        mock.patch.object(m, "PI_COMPOSE_LIVE", live),
        mock.patch.object(m.st, "session_state", ss),
        mock.patch.object(m, "load_hold_extra_files", return_value=[("견적서.pdf", b"%PDF-keep")]),
    ):
        m._consume_hold_edit_open()
    assert ss["pi_hold_extra_kept"] == [{"name": "견적서.pdf", "data": b"%PDF-keep"}]
    assert m.delete_hold_mail(first["id"], path) is True
    assert m.load_hold_extra_files(kept_only, path) == []


def test_rehydrate_keeps_price_increase_subject_after_restart():
    import os
    import tempfile
    from unittest import mock

    import price_increase_tab as m

    path = os.path.join(tempfile.mkdtemp(), "compose_live.json")
    m.save_compose_live(
        {
            "subject": "[신일가스] 가격인상 조정의 건",
            "body": "내일 방문합니다.",
            "to": "dreamlaser@naver.com",
            "cc": "",
        },
        path,
    )
    ss = {}
    with mock.patch.object(m, "PI_COMPOSE_LIVE", path), mock.patch.object(m.st, "session_state", ss):
        m._rehydrate_compose_text()
    assert ss["pi_mail_compose_subject"] == "[신일가스] 가격인상 조정의 건"
    assert ss["pi_mail_compose_body"] == "내일 방문합니다."
    assert ss["pi_mail_draft"]["subject"] == "[신일가스] 가격인상 조정의 건"
    ss.pop("pi_mail_compose_subject")
    ss.pop("pi_mail_compose_body")
    with mock.patch.object(m, "PI_COMPOSE_LIVE", path), mock.patch.object(m.st, "session_state", ss):
        m._open_mail_compose_dialog(
            client="드림레이저",
            email="",
            title="제품가격 조정의 건",
            body="",
            pdf_name="공문.pdf",
            letter_kwargs={},
            keep_compose=False,
        )
    assert ss["pi_mail_draft"]["subject"] == "[신일가스] 가격인상 조정의 건"
    assert ss["pi_mail_draft"]["body"] == "내일 방문합니다."


def test_fresh_mail_drops_previous_recipients():
    from unittest import mock

    import price_increase_tab as m

    ss = {
        "pi_fresh_mail": True,
        "pi_single_email": "dreamlaser@naver.com, mskt2020@naver.com",
        "pi_single_cc": "old@b.com",
        "pi_email_auto": "dreamlaser@naver.com",
        "pi_single_clients": ["드림레이저"],
        "pi_single_client": "드림레이저",
        "pi_hold_editing_id": "hold1",
        "pi_skip_email_fill": True,
        "pi_mail_draft": {"to": "dreamlaser@naver.com", "cc": "old@b.com", "subject": "제목", "body": "본문"},
    }
    with mock.patch.object(m.st, "session_state", ss), mock.patch.object(m, "save_compose_live"):
        m._pi_apply_fresh_mail()
    assert ss["pi_single_email"] == ""
    assert ss["pi_single_cc"] == ""
    assert ss["pi_single_clients"] == []
    assert ss["pi_mail_draft"]["to"] == ""
    assert ss["pi_mail_draft"]["subject"] == "제목"
    assert "pi_fresh_mail" not in ss
    assert "pi_hold_editing_id" not in ss
    src = open("price_increase_tab.py", encoding="utf-8").read()
    hold = src.split("elif do_hold", 1)[1].split("elif do_cancel", 1)[0]
    assert 'st.session_state["pi_fresh_mail"] = True' in hold


def test_new_client_selection_drops_previous_recipients():
    from unittest import mock

    import price_increase_tab as m

    ss = {
        "pi_email_client": "드림레이저",
        "pi_single_email": "dreamlaser@naver.com, mskt2020@naver.com",
        "pi_email_auto": "",
        "pi_mail_draft": {"to": "dreamlaser@naver.com, mskt2020@naver.com"},
        "pi_single_clients": ["엔케이철강"],
        "_pi_client_alias": {},
        "_pi_mail_df_cache": None,
    }
    with mock.patch.object(m.st, "session_state", ss), mock.patch.object(
        m, "lookup_emails_for_clients", return_value=("nksteel@hanmail.net", ["엔케이철강"], [])
    ):
        m._pi_on_clients_change()
    assert ss["pi_single_email"] == "nksteel@hanmail.net"
    assert "dreamlaser@naver.com" not in ss["pi_single_email"]
    assert "mskt2020@naver.com" not in ss["pi_single_email"]


def test_hold_letter_preview_fields_from_kwargs():
    assert hold_letter_preview_fields({"body": "메일만", "attach_letter": False}) is None
    prev = hold_letter_preview_fields(
        {
            "client": "태광기업",
            "attach_letter": True,
            "letter_kwargs": {
                "client": "태광기업",
                "title": "제품가격 조정의 건",
                "doc_no": "신일(1)-2611-0000",
                "send_date": "2026-11-26",
                "effective": "2026-12-01",
                "letter_paras": {"C16": "1. 귀사의 일익 번창하심을 기원하며"},
                "items": [{"품목명": "N2", "기존단가": 100, "인상적용단가": 110}],
            },
        }
    )
    assert prev is not None
    assert prev["client"] == "태광기업"
    assert prev["title"] == "제품가격 조정의 건"
    assert prev["doc_no"] == "신일(1)-2611-0000"
    assert prev["send_date"] == date(2026, 11, 26)
    assert "1. 귀사의 일익 번창하심을 기원하며" in prev["letter_body"]
    assert prev["items"][0]["품목명"] == "N2"


def test_hold_save_refreshes_hold_list():
    src = open("price_increase_tab.py", encoding="utf-8").read()
    hold = src.split("elif do_hold", 1)[1].split("elif do_cancel", 1)[0]
    assert "_pi_rerun(full=True)" not in hold
    assert "_pi_request_hold_tab()" in hold
    commit = src.split("def _pi_commit_hold_from_screen", 1)[1].split("\ndef ", 1)[0]
    assert "pi_hold_flash" in commit
    assert "pi_hold_show" in commit
    assert "def _pi_focus_hold_tab" in src
    hold_fn = src.split("def _render_pi_hold_mail", 1)[1].split("\ndef ", 1)[0]
    assert "pi_hold_open_" in hold_fn
    assert "on_click=_pi_hold_open_subject" in hold_fn
    assert "_render_pi_live_letter_page" in hold_fn
    assert "hold_letter_preview_fields" in hold_fn
    assert "메일 내용" not in hold_fn
    assert "pi_hold_body_" not in hold_fn
    assert "st.selectbox" not in hold_fn
    assert "메일을 선택하면" not in hold_fn
    assert "st.columns([1, 1]" in hold_fn
    assert "공문 미리보기" in hold_fn
    assert "compact=True" in hold_fn
    assert "@st.fragment" in src.split("def _render_pi_hold_mail", 1)[0][-60:]
    assert "제목을 누르면 왼쪽 공문이 열립니다" in hold_fn
    # 임시저장 발송 후 이력 탭이 갱신되도록 앱 전체 rerun
    send_tail = hold_fn.split('key="pi_hold_send"', 1)[1]
    assert "_pi_rerun(full=True)" in send_tail
    assert "pi_hold_send_flash" in send_tail
    assert "pi_hold_send_flash" in hold_fn
    hist = src.split("def _render_pi_sent_history", 1)[1].split("\ndef ", 1)[0]
    assert "pi_sent_log_rev" in hist
    assert "_pi_client_search_fold" in src
    assert "def _pi_letter_image_uris" in src
    assert 'st.button("수정"' in hold_fn
    assert "pi_hold_edit_{hold_id}" in hold_fn
    edit_branch = hold_fn.split('st.button("수정"', 1)[1].split("if checked and hold_id", 1)[0]
    assert "_pi_rerun(full=True)" not in edit_branch
    assert "_pi_rerun_mail_fragment()" in edit_branch
    assert "pi_hold_edit_seq" in edit_branch
    assert "def _pi_hold_edit_kick_button" in src
    clicker = src.split("def _pi_click_session_button", 1)[1].split("\ndef ", 1)[0]
    assert "nonce" in clicker
    assert "data-pi-stamp" in clicker
    focus = src.split("def _pi_focus_single_tab", 1)[1].split("\ndef ", 1)[0]
    assert "pi_hold_edit_seq" in focus
    assert "저장시각" in hold_fn
    assert "hold_mail_label(row)" not in hold_fn.split("if not rows", 1)[-1].split("by_id", 1)[0]
    assert "pi_hold_edit_pending" in hold_fn
    assert "save_compose_hold" in commit
    compose = src.split("def _render_pi_left_mail_compose", 1)[1].split("\ndef ", 1)[0]
    assert '"다시 임시저장" if editing_hold else "임시저장"' in compose
    left = src.split("def _render_pi_left_panel", 1)[1].split("\ndef ", 1)[0]
    assert "_render_pi_history_excel_print" in left
    assert "show_print=True" in left
    letter = src.split("def _render_pi_live_letter_page", 1)[1].split("\ndef ", 1)[0]
    assert "인쇄하기" in letter
    assert "window.print()" in letter
    assert "show_print" in letter


def test_first_hold_appends_and_edit_updates_same_mail():
    import os
    import tempfile

    from price_increase_tab import load_hold_mail, save_compose_hold

    folder = tempfile.mkdtemp()
    path = os.path.join(folder, "hold_mail.json")
    first, updated = save_compose_hold(
        subject="처음 제목",
        body="처음 본문",
        to="a@b.com",
        client="경민산업",
        path=path,
    )
    assert updated is False
    rows = load_hold_mail(path)
    assert len(rows) == 1
    assert rows[0]["id"] == first["id"]
    assert rows[0]["subject"] == "처음 제목"
    again, updated = save_compose_hold(
        edit_id=first["id"],
        subject="고친 제목",
        body="고친 본문",
        to="a@b.com",
        client="경민산업",
        path=path,
    )
    rows = load_hold_mail(path)
    assert updated is True
    assert len(rows) == 1
    assert again["id"] == first["id"]
    assert rows[0]["subject"] == "고친 제목"
    assert rows[0]["body"] == "고친 본문"


def test_bind_manual_email_to_client_without_contact():
    import os
    import tempfile
    from unittest import mock

    import pandas as pd

    import price_increase_tab as m

    folder = tempfile.mkdtemp()
    path = os.path.join(folder, "mail_contacts.csv")
    empty = pd.DataFrame(columns=["거래처", "이메일", "비고"])
    with mock.patch.object(m, "PI_MAIL_CSV", path), mock.patch.object(
        m, "load_mail_contacts", return_value=empty
    ):
        df, saved = m.bind_manual_emails_to_clients(
            "blt@example.com",
            ["비엘티(구.에스앤케이)"],
            mail_df=empty,
            note="테스트",
        )
    assert saved == ["비엘티(구.에스앤케이)"]
    assert os.path.isfile(path)
    loaded = pd.read_csv(path)
    assert list(loaded["거래처"]) == ["비엘티(구.에스앤케이)"]
    assert list(loaded["이메일"]) == ["blt@example.com"]
    # 이미 있으면 다시 안 덮음
    df2, saved2 = m.bind_manual_emails_to_clients(
        "other@example.com",
        ["비엘티(구.에스앤케이)"],
        mail_df=df,
    )
    assert saved2 == []
    assert list(df2["이메일"]) == ["blt@example.com"]


def test_hold_client_prefers_selected_over_stale_draft_name():
    import os
    import tempfile

    from price_increase_tab import (
        delete_hold_mail,
        load_hold_mail,
        resolve_hold_client,
        save_compose_hold,
    )

    assert (
        resolve_hold_client(
            client="일광잉크페인트",
            letter_kwargs={"client": "비엘티(구.에스앤케이)"},
            to="3023526@gmail.com",
            picked=["비엘티(구.에스앤케이)"],
        )
        == "비엘티(구.에스앤케이)"
    )
    assert (
        resolve_hold_client(
            client="일광잉크페인트",
            letter_kwargs={"client": "비엘티(구.에스앤케이)"},
            to="3023526@gmail.com",
            picked=[],
        )
        == "비엘티(구.에스앤케이)"
    )
    folder = tempfile.mkdtemp()
    path = os.path.join(folder, "hold_mail.json")
    saved, updated = save_compose_hold(
        subject="가격인상",
        body="본문",
        to="3023526@gmail.com",
        client="일광잉크페인트",
        letter_kwargs={"client": "비엘티(구.에스앤케이)"},
        picked=["비엘티(구.에스앤케이)"],
        path=path,
    )
    assert updated is False
    assert saved["client"] == "비엘티(구.에스앤케이)"
    assert delete_hold_mail(saved["id"], path) is True
    assert load_hold_mail(path) == []
    src = open("price_increase_tab.py", encoding="utf-8").read()
    cancel = src.split("elif do_cancel", 1)[1].split("_render_pi_send_flash", 1)[0]
    assert "delete_hold_mail" in cancel


def test_mail_body_keeps_final_text_and_drops_only_signature():
    import price_increase_tab as m

    letter = (
        "발신: 신일가스 영업팀\n"
        "수신: [거래처명] [담당자 성함/직함] 님\n\n"
        "발신: 신일가스 영업팀 김혁수 과장\n\n"
        "항상 당사를 믿고 아낌없는 성원을 보내주시는 귀사의 무궁한 발전을 기원합니다.\n"
        "감사합니다."
    )
    signed = m._with_mail_signature(letter)
    assert "Hyuksoo Kim" in signed
    back = m._strip_mail_signature(signed)
    assert back == letter.rstrip()
    assert "김혁수 과장" in back
    assert "감사합니다." in back
    assert m._strip_mail_signature(letter) == letter.rstrip()
    assert m._pi_compose_body_keep(letter, "") == letter.rstrip()
    assert m._pi_compose_body_keep("", signed) == letter.rstrip()
    assert m._pi_compose_body_keep("고친 최종본", signed) == "고친 최종본"


def test_new_client_reloads_price_table():
    from price_increase_tab import _pi_reload_prices_for_client

    assert _pi_reload_prices_for_client("", "대영가스상사", restoring=False) is True
    assert _pi_reload_prices_for_client("대영가스상사", "대영가스상사", restoring=False) is False
    assert _pi_reload_prices_for_client("일광잉크페인트", "대영가스상사", restoring=False) is True
    assert _pi_reload_prices_for_client("일광잉크페인트", "대영가스상사", restoring=True) is False
    assert _pi_reload_prices_for_client("", "", restoring=False) is False


def test_hold_save_is_written_before_redraw_and_letter_poll_is_off():
    import os
    import tempfile
    from unittest import mock

    import price_increase_tab as pit

    src = open("price_increase_tab.py", encoding="utf-8").read()
    assert "run_every=timedelta(seconds=3)" not in src
    assert "on_click=_pi_commit_hold_from_screen" in src
    folder = tempfile.mkdtemp()
    path = os.path.join(folder, "hold.json")
    ss = {
        "pi_mail_compose_subject": "제품가격 조정의 건",
        "pi_mail_compose_body": "본문",
        "pi_single_email": "a@b.com",
        "pi_single_cc": "",
        "pi_mail_draft": {"client": "대영가스상사", "staff": "김혁수"},
        "_pi_left_pack": {
            "client": "대영가스상사",
            "staff": "김혁수",
            "letter_kwargs": {},
            "picked": ["대영가스상사"],
            "pdf_name": "공문.pdf",
        },
        "pi_mail_attach_letter": False,
    }
    with (
        mock.patch.object(pit.st, "session_state", ss),
        mock.patch.object(pit, "_pi_selected_clients", return_value=["대영가스상사"]),
        mock.patch.object(pit, "_pi_bind_manual_emails_to_selected"),
    ):
        pit._pi_commit_hold_from_screen(path)
    rows = pit.load_hold_mail(path)
    assert len(rows) == 1
    assert rows[0]["client"] == "대영가스상사"
    assert rows[0]["subject"] == "제품가격 조정의 건"
    assert ss.get("pi_hold_show") is True


def test_mail_subject_body_not_wiped_on_tab_restore():
    src = open("app.py", encoding="utf-8").read()
    fn = src.split("def _dash_is_pi_widget_key", 1)[1].split("def ", 1)[0]
    assert "pi_mail_compose_subject" in fn
    assert "pi_mail_compose_body" in fn
    assert "return False" in fn


def test_mail_work_survives_leaving_the_tab():
    """다른 탭으로 갔다 오면 작성 중인 값은 남고, 버튼만 비운다."""
    src = open("app.py", encoding="utf-8").read()
    start = src.index("_DASH_PI_WIDGET_PREFIXES =")
    end = src.index("def _dash_is_wl_widget_key")
    ns: dict = {}
    exec(src[start:end], ns)
    keep = ns["_dash_is_pi_widget_key"]
    assert keep("pi_single_staff") is False
    assert keep("pi_single_clients") is False
    assert keep("pi_single_title") is False
    assert keep("pi_single_eff") is False
    assert keep("pi_letter_body_신일가스") is False
    assert keep("pi_letter_doc_no") is False
    assert keep("pi_letter_send_date") is False
    assert keep("pi_items_신일가스") is False
    assert keep("pi_items_신일가스_editor_v2") is False
    assert keep("pi_include_price") is False
    assert keep("pi_global_pct") is False
    assert keep("pi_mail_compose_subject") is False
    assert keep("pi_mail_compose_body") is False
    assert keep("pi_bulk_staff") is False
    assert keep("pi_bulk_select_v0") is False
    assert keep("pi_single_dl_pdf_keep") is True
    assert keep("pi_left_send") is True
    assert keep("pi_bulk_send") is True
    assert keep("pi_dialog_pdf") is True
    assert keep("pi_body_reset") is True


def test_keep_mail_compose_when_letter_reattached():
    title, body = keep_existing_mail_compose(
        title="단가인상 안내",
        body="기본 공문 메일",
        existing_subject="회의 안내",
        existing_body="내일 방문합니다.",
        keep=True,
    )
    assert title == "회의 안내"
    assert body == "내일 방문합니다."
    title2, body2 = keep_existing_mail_compose(
        title="단가인상 안내",
        body="기본 공문 메일",
        existing_subject="회의 안내",
        existing_body="내일 방문합니다.",
        keep=False,
    )
    assert title2 == "단가인상 안내"
    assert body2 == "기본 공문 메일"
    title3, body3 = keep_existing_mail_compose(
        title="단가인상 안내",
        body="기본",
        existing_subject="",
        existing_body="",
        keep=True,
    )
    assert title3 == ""
    assert body3 == ""


def test_price_table_keeps_only_the_chosen_effective_date():
    import openpyxl
    import price_increase_tab as m

    wb = openpyxl.Workbook()
    ws = wb.active
    ws["C39"] = "                           • 시행 일자 : 2026년 07월 01일 출고분부터"
    m._write_price_adjust_table(
        ws,
        [{"품목명": "N2 (liter, Bulk)", "기존단가": 300, "인상적용단가": 310, "비고": ""}],
        "2026-12-01",
    )
    found = []
    stale = []
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=27):
        for cell in row:
            if not isinstance(cell.value, str):
                continue
            if "적용" in str(ws.cell(36, cell.column).value or "") or cell.value.endswith("일부"):
                found.append(cell.value)
            if "시행" in cell.value and "일자" in cell.value:
                stale.append(cell.value)
    assert any(v == "2026년12월1일부" for v in found)
    assert stale == []
    assert any(
        isinstance(cell.value, str) and "현재 공급가액 대비 +10원 인상" in cell.value
        for row in ws.iter_rows(min_row=36, max_row=ws.max_row, max_col=27)
        for cell in row
    )


def test_mail_staff_clients_survive_leaving_the_tab():
    """다른 탭을 다녀오면 담당자 위젯이 지워져도 그 사람 거래처만 남긴다."""
    import price_increase_tab as m

    opts = ["전체", "김혁수", "김명현"]
    # 위젯이 비고, 상단 필터·따라가기도 이미 김혁수여도 마지막 선택을 되돌린다.
    assert (
        m._pi_staff_widget_value(
            opts, current=None, saved="김혁수", dash="김혁수", follow="김혁수"
        )
        == "김혁수"
    )
    # 칸이 살아 있고 상단 필터가 바뀌면 그 사람을 따른다.
    assert (
        m._pi_staff_widget_value(
            opts, current="김혁수", saved="김혁수", dash="김명현", follow="김혁수"
        )
        == "김명현"
    )
    # 칸이 살아 있고 필터가 그대로면 건드리지 않는다.
    assert (
        m._pi_staff_widget_value(
            opts, current="김혁수", saved="김혁수", dash="김혁수", follow="김혁수"
        )
        is None
    )
    sales = pd.DataFrame(
        {
            "거래처": ["신일가스", "다른회사"],
            "담당자": ["김혁수", "김명현"],
        }
    )
    scoped = m.list_clients_for_letter(sales, "김혁수", pd.DataFrame())
    assert scoped == ["신일가스"]


def test_editor_edits_stay_put_until_a_real_refresh():
    """선택·인상단가를 매 실행마다 원본에 다시 넣으면 체크가 되돌아간다."""
    import inspect

    import price_increase_tab as m

    stored = [
        {
            "선택": True,
            "품목명": "N2 (kg, Bulk)",
            "기존단가": 310,
            "인상적용단가": 310,
            "월평균사용량": 4.7,
            "비고": "",
            "최근매출일": "2026-11-01",
        }
    ]
    live = [
        {
            "선택": False,
            "품목명": "N2 (kg, Bulk)",
            "기존단가": 310,
            "인상적용단가": 330,
            "월평균사용량": 4.7,
            "비고": "",
        }
    ]
    assert m._pi_editor_signature(stored) != m._pi_editor_signature(live)
    merged = m._pi_merge_editor_items(stored, live)
    assert merged[0]["선택"] is False
    assert int(merged[0]["인상적용단가"]) == 330
    assert merged[0]["최근매출일"] == "2026-11-01"
    # 같은 내용이면 새로고침 사유가 없다.
    assert m._pi_editor_signature(merged) == m._pi_editor_signature(live)
    src = inspect.getsource(m._render_items_table)
    assert "st.session_state[editor_key] = result" not in src
    assert src.count("_pi_rerun()") >= 4


def test_editor_checkbox_sits_left_of_name_and_old_price_is_optional():
    import price_increase_tab as m

    df = m._items_df_for_editor(
        [{"품목명": "N2 (kg, Bulk)", "기존단가": 310, "인상적용단가": 330, "선택": True}]
    )
    cols = list(df.columns)
    assert cols == m._PI_EDITOR_COLUMNS
    assert cols[0] == "선택"
    assert cols[1] == "제품명"
    shown = m._pi_price_preview_html(
        [{"품목명": "N2 (kg, Bulk)", "기존단가": 310, "인상적용단가": 330}],
        "2026-12-01",
        include_old=False,
    )
    assert "기존단가" not in shown
    assert "인상단가" not in shown
    assert "현재 공급가액 대비 +20원 인상" in shown
    assert "2026년12월1일부" in shown
    assert ">kg<" in shown
    kept = m._pi_price_preview_html(
        [{"품목명": "N2 (kg, Bulk)", "기존단가": 310, "인상적용단가": 330}],
        "2026-12-01",
        include_old=True,
    )
    assert "현재 공급가액 대비 +20원 인상" in kept
    assert "기존단가" not in kept


def test_editor_old_new_price_no_decimals():
    df = _items_df_for_editor(
        [{"품목명": "N2 (kg, Bulk)", "기존단가": 170.0, "인상적용단가": 200.0}]
    )
    assert int(df.loc[0, "기존단가"]) == 170
    assert int(df.loc[0, "인상단가"]) == 200
    src = open("price_increase_tab.py", encoding="utf-8").read()
    assert src.count('format="%d"') >= 2


def test_sent_log_shows_latest_client_first():
    import tempfile
    from pathlib import Path
    from unittest.mock import patch

    import price_increase_tab as pit

    with tempfile.TemporaryDirectory() as td:
        log = Path(td) / "sent_log.jsonl"
        log.write_text(
            '{"ts":"2026-09-11T12:00:00","date":"2026-09-11","client":"Z가람플랜트","email":"a@b.com","subject":"old","ok":true,"mode":"single","staff":"","items":1,"msg":"ok"}\n'
            '{"ts":"2026-10-29T09:11:04","date":"2026-10-29","client":"예성이엔지(아산)","email":"yesung@yesung-eng.com","subject":"가스 공급 단가 인상 안내의 건","ok":true,"mode":"single","staff":"","items":10,"msg":"ok"}\n',
            encoding="utf-8",
        )
        with (
            patch.object(pit, "PI_SENT_LOG", str(log)),
            patch.object(pit.st, "session_state", {}, create=True),
        ):
            df = pit.load_sent_log()
        assert str(df.iloc[0]["client"]) == "예성이엔지(아산)"
        summary = pit.sent_summary_by_client(df)
        assert str(summary.iloc[0]["거래처"]) == "예성이엔지(아산)"
        assert pit._sent_log_body_text(df.iloc[0].get("body")) == ""


def test_client_search_finds_laser_spelling():
    from price_increase_tab import (
        _client_options_with_aliases,
        _client_spell_aliases,
        _match_client_names,
    )

    names = ["드림레이저", "대진에스에이", "엔케이철강"]
    assert _match_client_names(names, "드림레이져") == ["드림레이저"]
    assert _match_client_names(names, "드림레이저") == ["드림레이저"]
    assert "드림레이져" in _client_spell_aliases("드림레이저")
    opts, alias_of = _client_options_with_aliases(names)
    assert "드림레이저" in opts
    assert "드림레이져" in opts
    assert alias_of["드림레이져"] == "드림레이저"
    src = open("price_increase_tab.py", encoding="utf-8").read()
    picker = src.split("def _render_single_client_picker", 1)[1].split("\ndef ", 1)[0]
    assert 'placeholder="거래처명 입력"' in picker
    assert "st.multiselect(" in picker


def test_sent_log_stores_body_and_client_search():
    import tempfile
    from pathlib import Path
    from unittest.mock import patch

    import price_increase_tab as pit

    with tempfile.TemporaryDirectory() as td:
        log = Path(td) / "sent_log.jsonl"
        log.write_text(
            '{"ts":"2026-09-11T12:00:00","date":"2026-09-11","client":"Z가람플랜트","email":"a@b.com","subject":"old","ok":true,"mode":"single","staff":"","items":1,"msg":"ok"}\n',
            encoding="utf-8",
        )
        with (
            patch.object(pit, "PI_SENT_LOG", str(log)),
            patch.object(pit, "PI_DRAFTS", td),
            patch.object(pit, "PI_DIR", td),
        ):
            pit.append_sent_log(
                client="예성이엔지(아산)",
                email="yesung@yesung-eng.com",
                subject="가스 공급 단가 인상 안내의 건",
                ok=True,
                body="안녕하세요\n단가를 안내합니다.",
            )
            df = pit.load_sent_log()
        new = df[df["client"].astype(str) == "예성이엔지(아산)"].iloc[0]
        old = df[df["client"].astype(str) == "Z가람플랜트"].iloc[0]
        assert "단가를 안내합니다" in pit._sent_log_body_text(new["body"])
        assert pit._sent_log_body_text(old["body"]) == ""
        hit = pit.filter_sent_log_by_client(df, "(아산)")
        assert list(hit["client"].astype(str)) == ["예성이엔지(아산)"]
        assert pit.filter_sent_log_by_client(df, "없는거래처").empty
        show = pit._sent_history_show(hit)
        assert "body" not in show.columns
        assert list(show.columns)[:4] == ["발송일", "거래처", "제목", "이메일"]
        gm = pd.DataFrame(
            [
                {
                    "ts": "2026-11-26T14:35:17",
                    "date": "2026-11-26",
                    "client": "지엠레이저",
                    "email": "a@b.c",
                    "subject": "가스가격",
                    "ok": True,
                    "mode": "hold",
                    "staff": "",
                    "items": 0,
                    "msg": "",
                    "body": "",
                }
            ]
        )
        assert not pit.filter_sent_log_by_client(gm, "지엠레이져").empty
        assert not pit.filter_sent_log_by_client(gm, "지엠레이저").empty


def test_picked_letter_body_stays_when_client_changes():
    from price_increase_tab import _pi_keep_letter_body

    chosen = "1. 질소가스 공급부족으로 가격을 조정합니다."
    bodies = {
        "pi_letter_body_갑": chosen,
        "pi_letter_body_을": "1.귀사의 무궁한 발전을 기원하며",
    }
    kept = _pi_keep_letter_body(
        client="을",
        body_key="pi_letter_body_을",
        prev_client="갑",
        pinned=True,
        bodies=bodies,
    )
    assert kept == chosen
    fresh = _pi_keep_letter_body(
        client="을",
        body_key="pi_letter_body_을",
        prev_client="갑",
        pinned=False,
        bodies=bodies,
    )
    assert fresh == "1.귀사의 무궁한 발전을 기원하며"


def test_letter_spacing_fills_the_page_gap():
    from price_increase_tab import _PI_LINE_H, _pi_letter_block_spacing

    line_h, section_gap, table_gap, fits = _pi_letter_block_spacing(
        n_lines=10,
        n_section_gaps=3,
        n_tight_gaps=2,
        table_h=40.0,
        room=150.0,
        has_table=True,
    )
    assert fits
    assert abs(line_h - _PI_LINE_H) < 0.01
    assert table_gap < section_gap
    used = 10 * line_h + 2 * 0.6 + 3 * section_gap + table_gap + 40.0
    assert used < 150.0
    assert used > 120.0
    tight = _pi_letter_block_spacing(
        n_lines=40,
        n_section_gaps=8,
        n_tight_gaps=0,
        table_h=40.0,
        room=80.0,
        has_table=True,
    )
    assert tight[3] is False


def test_flow_letter_body_removes_blank_gaps():
    from price_increase_tab import _pi_flow_letter_body

    raw = (
        "1. 귀사의 일익 번창하심을 기원합니다.\n"
        "\n"
        "2. 당사는 안정적인 가스공급에 최선을\n"
        "다해왔으나 수급이 불안정합니다.\n"
        "3. 이에 공급가격을 조정합니다."
    )
    out = _pi_flow_letter_body(raw)
    assert "\n\n" not in out
    assert out.splitlines() == [
        "1. 귀사의 일익 번창하심을 기원합니다.",
        "2. 당사는 안정적인 가스공급에 최선을 다해왔으나 수급이 불안정합니다.",
        "3. 이에 공급가격을 조정합니다.",
    ]


def test_default_letter_body_matches_price_adjustment_form():
    from price_increase_tab import _default_letter_body_text, _default_letter_title

    body = _default_letter_body_text()
    assert _default_letter_title() == "제품가격 조정의 건"
    assert body.startswith("1. 귀사의 일익 번창하심을 기원하며")
    assert "\n\n2. 당사는 안정적인 가스공급에 최선을 다해왔으나" in body
    assert "\n\n4. 다시 한번 귀사의 일익 번창하심을 기원하며" in body
    assert "무궁한 발전" not in body


def test_take_letter_file_body_keeps_manual_edits():
    from price_increase_tab import _pi_take_letter_file_body

    assert _pi_take_letter_file_body(
        picked="공문261119 · 제품가격 조정의 건",
        applied="",
        token="b",
        applied_token="",
        current="옛 문장",
        previous_file_body="",
        new_body="1. 새 문장",
    )
    assert _pi_take_letter_file_body(
        picked="공문261119 · 제품가격 조정의 건",
        applied="공문261119 · 제품가격 조정의 건",
        token="new",
        applied_token="old",
        current="1. 파일 문장",
        previous_file_body="1. 파일 문장",
        new_body="1. 고친 파일 문장",
    )
    assert not _pi_take_letter_file_body(
        picked="공문261119 · 제품가격 조정의 건",
        applied="공문261119 · 제품가격 조정의 건",
        token="new",
        applied_token="old",
        current="1. 내가 고친 문장",
        previous_file_body="1. 파일 문장",
        new_body="1. 고친 파일 문장",
    )


def test_price_letter_book_title_fills_body():
    import os
    import tempfile
    from openpyxl import Workbook

    from price_increase_tab import _pi_letter_title_from_line, _pi_read_price_letters

    assert _pi_letter_title_from_line("제    목 : 제품가격 조정의 건") == "제품가격 조정의 건"
    wb = Workbook()
    ws = wb.active
    ws.title = "공문261119"
    ws["C12"] = "제    목 : 제품가격 조정의 건"
    ws["C16"] = "1. 귀사의 일익 번창하심을 기원합니다."
    ws["C18"] = "2. 질소가스 공급부족으로 가격을 조정합니다."
    ws["C29"] = "- 아     래 -"
    ws["C31"] = "품명"
    fd, path = tempfile.mkstemp(suffix=".xlsx")
    os.close(fd)
    try:
        wb.save(path)
        rows = _pi_read_price_letters(path)
    finally:
        os.remove(path)
    assert len(rows) == 1
    assert rows[0]["title"] == "제품가격 조정의 건"
    assert rows[0]["label"].endswith("· 제품가격 조정의 건")
    assert "질소가스" in rows[0]["body"]
    assert "품명" not in rows[0]["body"]
    assert "아래" not in rows[0]["body"]


def test_letter_folder_lists_every_xlsx():
    import os
    import tempfile

    from price_increase_tab import _pi_letter_book_paths_in, _pi_read_price_letter_files

    folder = tempfile.mkdtemp()
    names = [
        "수소솟테이지 공문.xlsx",
        "채권독촉공문.xlsx",
        "탄산단가인상공문.xlsx",
        "26년 가격조정공문_20261119.xlsx",
        "26년 가격조정공문_20261119(최종).xlsx",
        "~$채권독촉공문.xlsx",
    ]
    try:
        from openpyxl import Workbook

        for i, name in enumerate(names):
            wb = Workbook()
            ws = wb.active
            ws.title = "본문"
            ws["C12"] = f"제    목 : 안내 {i}"
            ws["C16"] = "1. 본문입니다."
            if "채권" in name:
                ws["C18"] = "- 아 래 -"
                ws["C20"] = "미수 총액 : 금 1원"
            path = os.path.join(folder, name)
            wb.save(path)
            os.utime(path, (1_700_000_000 + i, 1_700_000_000 + i))
        paths = _pi_letter_book_paths_in(folder)
        assert [os.path.basename(p) for p in paths] == list(reversed(names[:-1]))
        rows = _pi_read_price_letter_files(paths)
        labels = [row["label"] for row in rows]
        assert len(labels) == 5
        assert any("수소솟테이지 공문 · 안내" in label for label in labels)
        assert any("채권독촉공문 · 안내" in label for label in labels)
        assert any("가격조정공문_20261119(최종) · 안내" in label for label in labels)
        bond = next(row for row in rows if row["label"].startswith("채권독촉공문"))
        assert "미수 총액" in bond["body"]
        older = os.path.join(folder, "26년 가격조정공문_20261119.xlsx")
        newer = os.path.join(folder, "26년 가격조정공문_20261119(최종).xlsx")
        from openpyxl import load_workbook as _load

        for path, line in ((older, "1. 예전 문장"), (newer, "1. 최종 문장")):
            book = _load(path)
            book.active["C16"] = line
            book.save(path)
            book.close()
        merged = _pi_read_price_letter_files([newer, older])
        same = [row for row in merged if row.get("key") == "본문|안내 4"]
        assert len(same) == 1
        assert "최종 문장" in same[0]["body"]
        assert "예전 문장" not in same[0]["body"]
    finally:
        for name in os.listdir(folder):
            os.remove(os.path.join(folder, name))
        os.rmdir(folder)


def test_letter_price_table_shows_increase_against_current_price():
    from price_increase_tab import (
        _pi_adjust_price_text,
        _pi_letter_price_rows,
        _pi_letter_unit,
        _pi_price_preview_html,
    )

    assert _pi_letter_unit("AR (kg, Bulk)") == "kg"
    assert _pi_letter_unit("N2 (liter, Bulk)") == "liter"
    assert _pi_letter_unit("O2 (공업용, 40L)") == "BT"
    assert _pi_letter_unit("Ar (일반)") == "BT"
    assert _pi_letter_unit("용기검사 (일반)") == ""
    assert _pi_adjust_price_text(600, 620) == "현재 공급가액 대비 +20원 인상"
    assert _pi_adjust_price_text(12800, 13200) == "현재 공급가액 대비 +400원 인상"
    rows = _pi_letter_price_rows(
        [
            {"품목명": "AR (kg, Bulk)", "기존단가": 600, "인상적용단가": 620, "비고": ""},
            {"품목명": "O2 (공업용, 40L)", "기존단가": 7500, "인상적용단가": 8000, "비고": "AR 혼합가스 일체"},
        ],
        "2026-12-01",
    )
    assert rows[0]["조정 가격"] == "현재 공급가액 대비 +20원 인상"
    assert rows[0]["적용일자"] == "2026년12월1일부"
    assert rows[1]["단위"] == "BT"
    assert rows[1]["비고"] == "AR 혼합가스 일체"
    html = _pi_price_preview_html(
        [{"품목명": "AR (kg, Bulk)", "기존단가": 600, "인상적용단가": 620, "비고": ""}],
        "2026-12-01",
    )
    assert "품명" in html and "조정 가격" in html and "적용일자" in html
    assert "현재 공급가액 대비 +20원 인상" in html
    assert "600" not in html and "620" not in html


def test_price_preview_html_lists_saved_rows():
    from price_increase_tab import _pi_price_preview_html

    html = _pi_price_preview_html(
        [
            {"품목명": "N2", "기존단가": 200, "인상적용단가": 220, "비고": "A"},
            {"품목명": "  ", "기존단가": 1, "인상적용단가": 1, "비고": ""},
        ],
        "2026-11-01",
    )
    assert "단가 조정 내용" in html
    assert "N2" in html
    assert "현재 공급가액 대비 +20원 인상" in html
    assert "2026년11월1일부" in html
    assert "220" not in html
    assert _pi_price_preview_html([], "2026-11-01") == ""


def test_hold_mail_keeps_subject_and_recipient():
    import os
    import tempfile
    from datetime import date

    from price_increase_tab import (
        append_hold_mail,
        hold_mail_label,
        hold_recipient_label,
        load_hold_mail,
        _pi_restore_letter_kwargs,
    )

    folder = tempfile.mkdtemp()
    path = os.path.join(folder, "hold_mail.json")
    try:
        saved = append_hold_mail(
            {
                "to": "buyer@example.com",
                "cc": "",
                "subject": "제품가격 조정의 건",
                "body": "본문입니다.",
                "client": "경민산업",
                "attach_letter": True,
                "pdf_name": "공문.pdf",
                "letter_kwargs": {"send_date": date(2026, 11, 1), "title": "제품가격 조정의 건"},
                "send": True,
            },
            path,
        )
        rows = load_hold_mail(path)
        assert len(rows) == 1
        assert rows[0]["id"] == saved["id"]
        assert rows[0]["subject"] == "제품가격 조정의 건"
        assert rows[0]["to"] == "buyer@example.com"
        assert hold_recipient_label(rows[0]) == "경민산업 · buyer@example.com"
        assert "제품가격 조정의 건 · 경민산업 · buyer@example.com" in hold_mail_label(rows[0])
        assert hold_recipient_label({"to": "a@b.com"}, pd.DataFrame(columns=["거래처", "이메일"])) == "a@b.com"
        book = pd.DataFrame([{"거래처": "대진에스에이", "이메일": "djsy7615@naver.com"}])
        assert (
            hold_recipient_label({"to": "djsy7615@naver.com", "client": "일반메일"}, book)
            == "대진에스에이 · djsy7615@naver.com"
        )
        restored = _pi_restore_letter_kwargs(rows[0]["letter_kwargs"])
        assert restored["send_date"] == date(2026, 11, 1)
    finally:
        if os.path.isfile(path):
            os.remove(path)
        os.rmdir(folder)


def test_hold_tab_sits_between_bulk_and_history():
    src = open("price_increase_tab.py", encoding="utf-8").read()
    tabs = src.split('["개별 발송", "일괄 발송", "임시저장", "발송 이력"]', 1)
    assert len(tabs) == 2
    compose = src.split("def _render_pi_left_mail_compose", 1)[1].split("\ndef ", 1)[0]
    assert compose.index('"다시 임시저장" if editing_hold else "임시저장"') < compose.index(
        '"최종 발송"'
    )


def test_sent_history_opens_body_from_row():
    src = open("price_increase_tab.py", encoding="utf-8").read()
    hist = src.split("def _render_pi_sent_history", 1)[1].split("\ndef ", 1)[0]
    assert "거래처 검색" in hist
    assert "filter_sent_log_by_client" in hist
    assert "on_select=_pi_hist_remember_selection" in hist
    assert 'selection_mode="single-row"' in hist
    assert "메일 본문" in hist
    assert "첨부 공문" in hist
    assert "sent_letter_preview_fields" in hist
    assert "_render_pi_live_letter_page" in hist
    assert "공문 PDF 다운로드" in hist
    assert "letter_kwargs" in src.split("def append_sent_log", 1)[1].split("\ndef ", 1)[0]
    assert "def sent_letter_preview_fields" in src
    assert "_pi_dataframe_selected_rows" in src
    assert "def _pi_hist_remember_selection" in src
    # fragment 안 dataframe 선택은 본문이 안 열리는 경우가 있어 쓰지 않는다
    before = src.split("def _render_pi_sent_history", 1)[0][-80:]
    assert "@st.fragment" not in before
    assert src.count("body=body") >= 2
    assert "body=_with_mail_signature(body_b)" in src


def test_append_sent_log_keeps_letter_for_history():
    import tempfile
    from pathlib import Path
    from unittest.mock import patch
    import price_increase_tab as pit

    with tempfile.TemporaryDirectory() as td:
        log = Path(td) / "sent_log.jsonl"
        with (
            patch.object(pit, "PI_SENT_LOG", str(log)),
            patch.object(pit, "PI_DRAFTS", td),
            patch.object(pit, "PI_DIR", td),
            patch.object(pit.st, "session_state", {}, create=True),
        ):
            pit.append_sent_log(
                client="드림레이저",
                email="a@b.c",
                subject="가스가격",
                ok=True,
                mode="hold",
                body="메일본문",
                attach_letter=True,
                letter_kwargs={
                    "client": "드림레이저",
                    "title": "제품가격 조정의 건",
                    "letter_paras": {"C16": "1. 귀사의 일익 번창하심을 기원하며"},
                    "items": [{"품목명": "N2", "인상단가": 100}],
                },
            )
            df = pit.load_sent_log()
        rec = df.iloc[0]
        preview = pit.hold_letter_preview_fields(rec)
        assert preview is not None
        assert preview["title"] == "제품가격 조정의 건"
        assert "귀사의 일익" in preview["letter_body"]
        assert preview["items"][0]["품목명"] == "N2"


def test_sent_letter_preview_restores_from_mail_body():
    import price_increase_tab as pit
    from unittest.mock import patch

    rec = {
        "client": "드림레이저",
        "subject": "[신일가스] 가스가격 조정의 건",
        "date": "2026-11-26",
        "body": (
            "1. 귀사의 일익 번창하심을 기원하며, 항상 폐사에 베풀어 주신 후의에 감사드립니다.\n\n"
            "2. 당사는 안정적인 가스공급에 최선을 다해왔으나 수급 불안정이 이어지고 있습니다.\n\n"
            "3. 이에 당사는 부득이하게 공급가격을 조정하고자 하오니 깊은 이해를 부탁드립니다.\n\n"
            "김혁수 과장"
        ),
        "attach_letter": None,
        "letter_kwargs": None,
    }
    with patch.object(pit, "_pi_hist_price_items", return_value=[]):
        preview = pit.sent_letter_preview_fields(rec)
    assert preview is not None
    assert preview["title"] == "가스가격 조정의 건"
    assert "귀사의 일익" in preview["letter_body"]
    assert preview.get("from_mail_body") is True
    assert preview.get("items_missing") is True
    assert preview.get("items") == []


def test_sent_letter_preview_fills_missing_prices_as_estimate():
    import price_increase_tab as pit
    from unittest.mock import patch

    rec = {
        "client": "드림레이저",
        "subject": "[신일가스] 가스가격 조정의 건",
        "date": "2026-11-26",
        "body": "1. 귀사의 일익 번창하심을 기원하며",
        "attach_letter": None,
        "letter_kwargs": None,
    }
    filled = [
        {
            "선택": True,
            "품목명": "N2 (kg, Bulk)",
            "기존단가": 170.0,
            "인상적용단가": 200.0,
        }
    ]
    with patch.object(pit, "_pi_hist_price_items", return_value=filled):
        preview = pit.sent_letter_preview_fields(rec)
    assert preview is not None
    assert preview.get("items_missing") is False
    assert preview.get("items_estimated") is True
    assert float(preview["items"][0]["인상적용단가"]) == 200.0
    assert "단가 조정 내용" in pit._pi_price_preview_html(preview["items"], "")


def test_hist_price_items_skips_sales_same_price():
    import price_increase_tab as pit
    from unittest.mock import patch

    same = [
        {
            "선택": True,
            "품목명": "O2 (kg, Bulk)",
            "기존단가": 200.0,
            "인상적용단가": 200.0,
        }
    ]
    raised = [
        {
            "선택": True,
            "품목명": "O2 (kg, Bulk)",
            "기존단가": 200.0,
            "인상적용단가": 230.0,
        }
    ]
    assert pit._pi_items_have_raise(same) is False
    assert pit._pi_items_have_raise(raised) is True
    state = {pit._items_key("태성레이저(벌크)"): same}
    with patch.object(pit.st, "session_state", state), patch.object(
        pit, "load_hold_mail", return_value=[]
    ):
        assert pit._pi_hist_price_items("태성레이저(벌크)") == []
    state[pit._items_key("태성레이저(벌크)")] = raised
    with patch.object(pit.st, "session_state", state), patch.object(
        pit, "load_hold_mail", return_value=[]
    ):
        got = pit._pi_hist_price_items("태성레이저(벌크)")
    assert float(got[0]["인상적용단가"]) == 230.0


def test_sent_letter_preview_keeps_stored_prices():
    import price_increase_tab as pit

    rec = {
        "client": "드림레이저",
        "subject": "[신일가스] 가스가격 조정의 건",
        "date": "2026-11-26",
        "body": "1. 귀사의 일익 번창하심을 기원하며",
        "attach_letter": True,
        "letter_kwargs": {
            "client": "드림레이저",
            "title": "가스가격 조정의 건",
            "letter_paras": {"C16": "1. 귀사의 일익 번창하심을 기원하며"},
            "items": [
                {
                    "선택": True,
                    "품목명": "N2 (kg, Bulk)",
                    "기존단가": 170.0,
                    "인상적용단가": 200.0,
                }
            ],
        },
    }
    preview = pit.sent_letter_preview_fields(rec)
    assert preview is not None
    assert preview.get("items_missing") is False
    assert preview.get("items_estimated") is False
    assert float(preview["items"][0]["기존단가"]) == 170.0
    assert float(preview["items"][0]["인상적용단가"]) == 200.0
    assert "단가 조정 내용" in pit._pi_price_preview_html(preview["items"], "")


def test_sent_letter_preview_loads_same_price_lines_from_mail_body():
    import price_increase_tab as pit
    from unittest.mock import patch

    rec = {
        "client": "대진에스에이",
        "subject": "제품가격 조정의 건",
        "date": "2026-11-20",
        "body": (
            "대진에스에이 귀중\n\n"
            "시행일: 2026년 11월 01일 출고분부터\n\n"
            "· N2 (kg, Bulk): 200원 ➠ 200원\n"
            "· O2 (LGC, 175L): 78,000원 ➠ 78,000원\n"
        ),
        "letter_kwargs": None,
    }
    with patch.object(
        pit,
        "_pi_hist_price_items",
        return_value=[
            {
                "선택": True,
                "품목명": "다른표",
                "기존단가": 1.0,
                "인상적용단가": 9.0,
            }
        ],
    ):
        preview = pit.sent_letter_preview_fields(rec)
    assert preview is not None
    assert preview.get("items_missing") is False
    assert preview.get("items_source") == "body"
    assert preview["items"][0]["품목명"] == "N2 (kg, Bulk)"
    assert float(preview["items"][0]["인상적용단가"]) == 200.0
    assert preview["items"][1]["품목명"] == "O2 (LGC, 175L)"
    assert float(preview["items"][1]["기존단가"]) == 78000.0
    assert preview.get("effective_s") == "2026-11-01"
    assert "단가 조정 내용" in pit._pi_price_preview_html(
        preview["items"], preview["effective_s"]
    )


def test_sent_letter_preview_does_not_borrow_other_mail_prices():
    import price_increase_tab as pit
    from unittest.mock import patch

    rec = {
        "client": "대진에스에이",
        "subject": "[신일가스] 가스가격 조정의 건",
        "date": "2026-11-26",
        "body": (
            "1. 귀사의 일익 번창하심을 기원하며, 항상 폐사에 베풀어 주신 후의에 감사드립니다.\n\n"
            "2. 당사는 안정적인 가스공급에 최선을 다해왔으나 수급 불안정이 이어지고 있습니다."
        ),
        "letter_kwargs": None,
    }
    with patch.object(pit, "_pi_hist_price_items", return_value=[]):
        preview = pit.sent_letter_preview_fields(rec)
    assert preview is not None
    assert preview.get("items_missing") is True
    assert preview.get("items") == []
    assert preview.get("items_source") == ""


def test_letter_price_table_uses_liter_name_for_liter_bulk():
    import pandas as pd
    import price_increase_tab as pit
    from unittest.mock import patch

    sales = pd.DataFrame(
        [
            {
                "거래처": "두산판금",
                "품목명": "N2 (kg, Bulk)",
                "_pi_bulk_unit": "liter",
                "단가": 279,
                "출고량": 10,
                "매출일_dt": "2026-11-20",
            },
            {
                "거래처": "두산판금",
                "품목명": "O2 (kg, Bulk)",
                "_pi_bulk_unit": "",
                "단가": 180,
                "출고량": 4,
                "매출일_dt": "2026-11-18",
            },
            {
                "거래처": "일반거래처",
                "품목명": "N2 (kg, Bulk)",
                "_pi_bulk_unit": "",
                "단가": 225,
                "출고량": 3,
                "매출일_dt": "2026-11-19",
            },
        ]
    )
    with patch.object(pit.st, "session_state", {}, create=True):
        liter_client = pit.latest_unit_prices(sales, "두산판금")
        kg_client = pit.latest_unit_prices(sales, "일반거래처")
    assert liter_client["품목명"].tolist() == ["N2 (liter, Bulk)", "O2 (kg, Bulk)"] or set(
        liter_client["품목명"]
    ) == {"N2 (liter, Bulk)", "O2 (kg, Bulk)"}
    n2 = liter_client[liter_client["품목명"] == "N2 (liter, Bulk)"].iloc[0]
    assert float(n2["기존단가"]) == 279
    assert kg_client["품목명"].tolist() == ["N2 (kg, Bulk)"]
    renamed = pit._pi_rename_liter_bulk_items(
        [{"품목명": "N2 (kg, Bulk)", "기존단가": 279}],
        liter_client,
    )
    assert renamed[0]["품목명"] == "N2 (liter, Bulk)"


def test_history_print_uses_excel_page_setup():
    from datetime import date

    import price_increase_tab as pit

    src = open("price_increase_tab.py", encoding="utf-8").read()
    hist = src.split("def _render_pi_sent_history", 1)[1].split("\ndef ", 1)[0]
    assert "_render_pi_history_excel_print" in hist
    preview = {
        "client": "테스트상사",
        "title": "가스가격 조정의 건",
        "doc_no": "신일(1)-2612-0007",
        "send_date": date(2026, 12, 9),
        "effective_s": "2027-01-01",
        "letter_body": "\n\n".join(
            pit._DEFAULT_LETTER_PARAS[c] for c in ("C16", "C18", "C19", "C21")
        ),
        "items": [
            {"품목명": "N2 (liter, Bulk)", "기존단가": 225, "인상적용단가": 240, "비고": ""},
            {"품목명": "O2 (LGC, 175L)", "기존단가": 38000, "인상적용단가": 44000, "비고": ""},
        ],
        "letter_kwargs": {},
    }
    html, height = pit._pi_letter_excel_print_html(preview, "테스트상사")
    assert height > 400
    assert "인쇄하기" in html
    assert html.find('id="pi-xl"') < html.find('id="pi-xl-print"')
    assert 'colspan="7"' in html
    assert 'colspan="8"' in html
    assert "현재 공급가액 대비 +15원 인상" in html
    assert "2027년01월1일부" in html
    name_at = html.find("N2 (liter, Bulk)")
    assert name_at > 0 and "text-align:center" in html[max(0, name_at - 500) : name_at]
    assert "@page" in html
    assert "A4 portrait" in html
    assert "배율 88%" in html
    assert "N2 (liter, Bulk)" in html
    assert "가스가격 조정의 건" in html
    assert "신일(1)-2612-0007" in html
    assert "귀사의 일익" in html
    assert "무궁한 발전" not in html
    assert "data:image" in html
    assert "(주) 신 일 가 스" in html
    assert "대표자" in html


def test_letter_print_keeps_even_paragraph_gaps_and_centers_table():
    """1·2·3·4 간격은 균일하고, 단가표는 본문과 로고 사이 정중앙.

    글자 수로 행 높이를 다시 잡거나 빈 줄을 접어 표를 위·아래에 붙이면 깨진다.
    """
    from datetime import date
    from io import BytesIO

    from openpyxl import load_workbook

    import price_increase_tab as pit

    def sheet(items):
        preview = {
            "client": "경민산업",
            "title": "제품가격 조정의 건",
            "doc_no": "신일(1)-2612-0000",
            "send_date": date(2026, 12, 10),
            "effective_s": "2026-12-01",
            "letter_body": "\n\n".join(
                pit._DEFAULT_LETTER_PARAS[c] for c in ("C16", "C18", "C19", "C21")
            ),
            "items": items,
            "letter_kwargs": {},
        }
        fields = pit._pi_history_print_kwargs(preview, "경민산업")
        raw = pit._build_letter_bytes(
            client=fields["client"],
            email=fields["email"],
            title=fields["title"],
            body=fields["body"],
            effective=fields["effective"],
            contact=fields["contact"],
            items=list(fields["items"] or []),
            doc_no=fields["doc_no"],
            send_date=fields["send_date"],
            letter_paras=fields["letter_paras"] or None,
        )
        wb = load_workbook(BytesIO(raw))
        ws = wb.active
        pit._pi_prepare_letter_print_sheet(
            ws,
            template_path=pit.resolve_letter_template(),
            letter_body=fields["letter_body"],
            doc_no=fields["doc_no"],
        )
        return ws

    def check(ws):
        body_last, table_first, table_last, rep_row, company_row = pit._pi_print_blocks(ws)
        assert table_first and table_last and rep_row and company_row
        blocks = []
        current = []
        for row in range(16, table_first):
            value = ws.cell(row, 3).value
            if isinstance(value, str) and value.strip():
                current.append(row)
            elif current:
                blocks.append(current)
                current = []
        if current:
            blocks.append(current)
        assert len(blocks) == 4, blocks
        gap_pt = pit._pi_mm_pt(pit._PI_SECTION_GAP)
        gaps = []
        for left, right in zip(blocks, blocks[1:]):
            gaps.append(
                sum(pit._pi_row_height_pt(ws, row) for row in range(left[-1] + 1, right[0]))
            )
        assert len(gaps) == 3
        assert max(gaps) - min(gaps) < 0.2, gaps
        assert abs(gaps[0] - gap_pt) < 0.2, gaps
        above = sum(pit._pi_row_height_pt(ws, row) for row in range(body_last + 1, table_first))
        below = sum(pit._pi_row_height_pt(ws, row) for row in range(table_last + 1, rep_row))
        assert above > 30 and below > 30, (above, below)
        assert abs(above - below) < 1.0, (above, below)
        total = sum(pit._pi_row_height_pt(ws, row) for row in range(2, company_row + 1))
        assert abs(total - pit._pi_print_content_height_pt(ws)) < 1.5, total

    two = [
        {"품목명": "N2 (liter, Bulk)", "기존단가": 225, "인상적용단가": 225, "비고": ""},
        {"품목명": "O2 (LGC, 175L)", "기존단가": 38000, "인상적용단가": 38000, "비고": ""},
    ]
    nine = two + [
        {"품목명": "CO2 (공업용, 40kg)", "기존단가": 22000, "인상적용단가": 22000, "비고": ""},
        {"품목명": "Ar (일반)", "기존단가": 12800, "인상적용단가": 12800, "비고": ""},
        {"품목명": "Mix (UHP, CO2 1.7% + N2)", "기존단가": 350000, "인상적용단가": 350000, "비고": ""},
        {"품목명": "O2 (공업용, 40L)", "기존단가": 3000, "인상적용단가": 3000, "비고": ""},
        {"품목명": "LPG (20kg)", "기존단가": 30000, "인상적용단가": 30000, "비고": ""},
        {"품목명": "N2 (공업용, 40L)", "기존단가": 3000, "인상적용단가": 3000, "비고": ""},
        {"품목명": "장비 판매", "기존단가": 338000, "인상적용단가": 338000, "비고": ""},
    ]
    five = two + [
        {"품목명": "N2 (LGC, 175L, 고압용)", "기존단가": 70000, "인상적용단가": 75000, "비고": ""},
        {"품목명": "O2 (공업용, 40L)", "기존단가": 10000, "인상적용단가": 11000, "비고": ""},
        {"품목명": "O2 (LGC, 175L, 고압용)", "기존단가": 70000, "인상적용단가": 75000, "비고": ""},
    ]
    check(sheet(two))
    check(sheet(five))
    check(sheet(nine))


def test_sent_letter_price_fills_months_without_shipment():
    """발주가 없는 달에는 공문 인상단가를 단가표에 넣는다. 출고가 있는 달은 매출 단가를 유지한다."""
    from price_increase_tab import apply_sent_increase_to_unit_prices

    months = [f"{i:02d}월" for i in range(1, 13)]
    prices = pd.DataFrame(
        {"26년 11월": [225.0, 22000.0]},
        index=["N2 (kg, Bulk)", "CO2 (공업용, 40kg)"],
    )
    qty = pd.DataFrame(
        {"26년 11월": [10.0, 2.0]},
        index=prices.index,
    )
    sales = pd.DataFrame({"거래처": ["한빛가스", "한빛가스"]})
    sent = [
        {
            "ok": True,
            "client": "한빛가스",
            "ts": "2026-12-01T09:00:00",
            "date": "2026-12-01",
            "letter_kwargs": {
                "effective": "2026-12-01",
                "items": [
                    {"선택": True, "품목명": "N2 (liter, Bulk)", "인상적용단가": 250},
                    {"선택": True, "품목명": "CO2 (공업용, 40kg)", "인상적용단가": 24000},
                    {"선택": False, "품목명": "Ar (일반)", "인상적용단가": 14000},
                ],
            },
        }
    ]
    out = apply_sent_increase_to_unit_prices(prices, qty, sales, [2026], months, sent)
    assert out.at["N2 (kg, Bulk)", "26년 11월"] == 225.0
    assert out.at["N2 (kg, Bulk)", "26년 12월"] == 250.0
    assert out.at["CO2 (공업용, 40kg)", "26년 12월"] == 24000.0
    assert "Ar (일반)" not in out.index

    shipped = prices.copy()
    shipped["26년 12월"] = [225.0, 22000.0]
    shipped["27년 01월"] = [260.0, 22000.0]
    shipped["27년 02월"] = [260.0, 22000.0]
    shipped_qty = qty.copy()
    shipped_qty["26년 12월"] = [0.0, 0.0]
    shipped_qty["27년 01월"] = [4.0, 0.0]
    shipped_qty["27년 02월"] = [0.0, 0.0]
    out2 = apply_sent_increase_to_unit_prices(
        shipped, shipped_qty, sales, [2026, 2027], months, sent
    )
    assert out2.at["N2 (kg, Bulk)", "26년 12월"] == 250.0
    assert out2.at["N2 (kg, Bulk)", "27년 01월"] == 260.0
    assert out2.at["N2 (kg, Bulk)", "27년 02월"] == 260.0
    assert out2.at["CO2 (공업용, 40kg)", "27년 01월"] == 24000.0
    assert out2.at["CO2 (공업용, 40kg)", "27년 02월"] == 24000.0

    jan_letter = [
        {
            "ok": True,
            "client": "한빛가스",
            "ts": "2026-12-09T09:00:00",
            "date": "2026-12-09",
            "letter_kwargs": {
                "effective": "2027-01-01",
                "items": [
                    {"선택": True, "품목명": "N2 (kg, Bulk)", "인상적용단가": 250},
                ],
            },
        }
    ]
    out_dec = apply_sent_increase_to_unit_prices(
        prices.loc[["N2 (kg, Bulk)"]],
        qty.loc[["N2 (kg, Bulk)"]],
        sales,
        [2026, 2027],
        months,
        jan_letter,
    )
    assert out_dec.at["N2 (kg, Bulk)", "26년 11월"] == 225.0
    assert out_dec.at["N2 (kg, Bulk)", "26년 12월"] == 250.0
    assert "27년 01월" not in out_dec.columns

    checked = [
        {
            "ok": True,
            "client": "한빛가스",
            "ts": "2026-12-01T15:00:00",
            "date": "2026-12-01",
            "letter_kwargs": {
                "effective": "2026-12-01",
                "items": [
                    {
                        "선택": True,
                        "품목명": "N2 (kg, Bulk)",
                        "기존단가": 225,
                        "인상적용단가": 265,
                        "기존확인": True,
                    }
                ],
            },
        }
    ]
    out_ok = apply_sent_increase_to_unit_prices(
        prices.loc[["N2 (kg, Bulk)"]],
        qty.loc[["N2 (kg, Bulk)"]],
        sales,
        [2026],
        months,
        checked,
    )
    assert out_ok.at["N2 (kg, Bulk)", "26년 12월"] == 265.0
    wrong_old = [
        {
            "ok": True,
            "client": "한빛가스",
            "ts": "2026-12-01T15:00:00",
            "date": "2026-12-01",
            "letter_kwargs": {
                "effective": "2026-12-01",
                "items": [
                    {
                        "선택": True,
                        "품목명": "N2 (kg, Bulk)",
                        "기존단가": 999,
                        "인상적용단가": 265,
                        "기존확인": True,
                    }
                ],
            },
        }
    ]
    out_skip = apply_sent_increase_to_unit_prices(
        prices.loc[["N2 (kg, Bulk)"]],
        qty.loc[["N2 (kg, Bulk)"]],
        sales,
        [2026],
        months,
        wrong_old,
    )
    assert out_skip.at["N2 (kg, Bulk)", "26년 11월"] == 225.0
    assert "26년 12월" not in out_skip.columns or out_skip.at["N2 (kg, Bulk)", "26년 12월"] != 265.0

    mixed = pd.DataFrame({"거래처": ["한빛가스", "다른가스"]})
    out3 = apply_sent_increase_to_unit_prices(prices, qty, mixed, [2026], months, sent)
    assert "26년 12월" not in out3.columns


def test_bulk_custom_mail_keeps_composed_subject_body_and_files():
    payload = bulk_custom_mail_payload(
        subject="  (주)신일가스 회사소개서 송부의 건  ",
        body="안녕하세요, 공급 안내입니다.\n",
        cc="desk@example.com",
        attach_letter=False,
        letter_title="제품가격 조정의 건",
        letter_body="1. 본문",
        effective="2026-12-01",
        source_client="신일가스",
        extra_files=[("소개서.pdf", b"%PDF-1"), {"name": "빈파일", "data": b""}],
    )
    assert payload["subject"] == "(주)신일가스 회사소개서 송부의 건"
    assert payload["body"] == "안녕하세요, 공급 안내입니다."
    assert payload["cc"] == "desk@example.com"
    assert payload["attach_letter"] is False
    assert bulk_custom_extra_attachments(payload) == [("소개서.pdf", b"%PDF-1")]
    assert bulk_custom_mail_payload(subject="  ", body="   ") == {}


def test_single_compose_can_hand_mail_to_bulk_send():
    src = open("price_increase_tab.py", encoding="utf-8").read()
    compose = src.split("def _render_pi_left_mail_compose", 1)[1].split("\ndef ", 1)[0]
    assert "일괄 발송으로 넘기기" in compose
    assert "bulk_custom_mail_payload" in compose
    assert 'pi_bulk_open_tab' in compose
    transfer = compose.split('key="pi_mail_to_bulk"', 1)[1].split("_pi_nav_blocked_now", 1)[0]
    assert "_pi_rerun_mail_fragment()" in transfer
    assert "_pi_rerun(full=True)" not in transfer
    finish = src.split("def _finish_pi_mail_send", 1)[1].split("\ndef ", 1)[0]
    assert "_pi_rerun_mail_fragment()" in finish
    assert "st.rerun()" not in finish
    bulk = src.split("with tab_bulk:", 1)[1].split("with tab_hold:", 1)[0]
    assert "_render_bulk_single_mail_preview" in bulk
    assert "개별 발송 내용" in bulk
    assert "공통 인상 적용" not in bulk
    assert "공통 제목" not in bulk
    assert "공통 시행일" not in bulk
    assert "개별 발송 내용 일괄 전송" in bulk
    assert "extra_attachments=custom_extra" in bulk
    assert bulk.index("_render_bulk_single_mail_preview") < bulk.index("담당자 (필수)")
    assert "_render_bulk_letter_attach" in bulk
    assert bulk.index("_render_bulk_letter_attach") < bulk.index("담당자 (필수)")
    assert "공문 PDF 첨부" in src
    assert "첨부할 공문을 지정하세요" in src
    assert "공문 PDF 파일" in src
    assert "letter_pick.get(\"attach_letter\")" in bulk
    assert "save_bulk_unregistered_emails" in bulk
    assert "미등록이면 주소를 적습니다" in bulk
    assert "이메일 칸에 주소를 적으면 거래처에 저장됩니다" in bulk
    assert "_pi_commit_bulk_email_on_leave" in bulk
    assert '_pi_click_inner_tab("일괄발송"' in src


def test_bulk_unregistered_email_is_saved_to_client():
    import os
    import tempfile
    from unittest import mock

    import price_increase_tab as m

    folder = tempfile.mkdtemp()
    path = os.path.join(folder, "mail_contacts.csv")
    mail_df = pd.DataFrame(
        [{"거래처": "이미등록", "이메일": "kept@example.com", "비고": ""}]
    )
    rows = pd.DataFrame(
        [
            {"거래처": "미등록상사", "이메일": "new@example.com"},
            {"거래처": "빈칸상사", "이메일": "(미등록)"},
            {"거래처": "이미등록", "이메일": "changed@example.com"},
            {"거래처": "잘못된상사", "이메일": "주소아님"},
        ]
    )
    with mock.patch.object(m, "PI_MAIL_CSV", path):
        saved_df, saved = save_bulk_unregistered_emails(rows, mail_df)
    assert saved == ["미등록상사"]
    assert bulk_typed_client_email("(미등록)") == ""
    assert bulk_typed_client_email("담당 new@example.com") == "new@example.com"
    loaded = pd.read_csv(path)
    by_client = dict(zip(loaded["거래처"], loaded["이메일"]))
    assert by_client["미등록상사"] == "new@example.com"
    assert by_client["이미등록"] == "kept@example.com"
    assert "빈칸상사" not in by_client
    assert "잘못된상사" not in by_client
    assert lookup_email_with_meta("미등록상사", saved_df)[0] == "new@example.com"


def test_mail_contact_save_mirrors_drive_copy():
    import os
    import tempfile
    from unittest import mock

    import price_increase_tab as m

    folder = tempfile.mkdtemp()
    cache = os.path.join(folder, "mail_contacts.csv")
    drive = os.path.join(folder, "drive")
    os.makedirs(drive)
    df = pd.DataFrame([{"거래처": "미등록상사", "이메일": "saved@example.com", "비고": ""}])
    df.to_csv(cache, index=False, encoding="utf-8-sig")
    with mock.patch(
        "drive_autoload.resolve_drive_dashboard_copy", return_value=drive
    ):
        m._mirror_mail_contacts_to_drive(cache)
    mirrored = pd.read_csv(os.path.join(drive, "메일연락처.csv"))
    assert list(mirrored["이메일"]) == ["saved@example.com"]

    other = os.path.join(folder, "other")
    os.makedirs(other)
    with mock.patch.object(m, "PI_MAIL_CSV", cache), mock.patch(
        "drive_autoload.resolve_drive_dashboard_copy", return_value=other
    ):
        m.save_mail_contacts(df)
    assert not os.path.exists(os.path.join(other, "메일연락처.csv"))


def test_bulk_letter_pdf_needs_a_designated_letter_or_file():
    letters = [
        {
            "label": "수소솟테이지 공문 · 수소시장 수급 불균형의 대한 안내의 건",
            "title": "수소시장 수급 불균형의 대한 안내의 건",
            "body": "1. 안내 본문",
        }
    ]
    chosen = bulk_letter_choice_payload(
        "수소솟테이지 공문 · 수소시장 수급 불균형의 대한 안내의 건",
        letters,
        fallback_title="제품가격 조정의 건",
        fallback_body="기본 본문",
    )
    assert chosen["letter_title"] == "수소시장 수급 불균형의 대한 안내의 건"
    assert chosen["letter_body"] == "1. 안내 본문"
    typed = bulk_letter_choice_payload("직접 적은 공문", letters)
    assert typed["letter_title"] == "직접 적은 공문"
    empty = bulk_letter_choice_payload("", letters, fallback_title="제품가격 조정의 건")
    assert empty["letter_label"] == ""
    assert bulk_letter_pdf_ready(attach_letter=False) is True
    assert bulk_letter_pdf_ready(attach_letter=True) is False
    assert bulk_letter_pdf_ready(attach_letter=True, letter_label=chosen["letter_label"]) is True
    assert bulk_letter_pdf_ready(attach_letter=True, uploaded_bytes=b"%PDF-1") is True