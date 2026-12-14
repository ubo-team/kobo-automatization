"""fieldwork_checks: the hidden rows every face-to-face form gets (owner, 13 Dec 2026). Synthetic forms only."""
import io
import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import fieldwork_checks as FC  # noqa: E402

SKIP = {"Anketuesi_ja", "emri_mbiemri", "numri_telefonit", "numri_telefonit_type"}


def form():
    survey = [{"type": "start", "name": "start"}, {"type": "end", "name": "end"},
              {"type": "geopoint", "name": "GPS", "label": ["GPS", "GPS"], "required": "true"},
              {"type": "select_one anketuesit_list", "name": "Anketuesi_ja", "label": ["Anketuesi/ja", "Enumerator"]},
              {"type": "begin_group", "name": "section_1", "label": ["A", "A"]},
              {"type": "select_one yn", "name": "A1", "label": ["A1?", "A1?"]},
              {"type": "integer", "name": "A2", "label": ["A2?", "A2?"]},
              {"type": "end_group", "name": "section_1_end"},
              {"type": "begin_group", "name": "section_2", "label": ["B", "B"]},
              {"type": "select_one yn", "name": "B1", "label": ["B1?", "B1?"]},
              {"type": "begin_repeat", "name": "repeat_3", "label": ["Members", "Members"]},
              {"type": "integer", "name": "age", "label": ["Age", "Age"]},
              {"type": "end_repeat", "name": "repeat_3_end"},
              {"type": "text", "name": "B2", "label": ["B2?", "B2?"]},
              {"type": "end_group", "name": "section_2_end"},
              {"type": "text", "name": "emri_mbiemri", "label": ["Emri", "Name"]}]
    choices = [{"list_name": "yn", "name": "1", "label": ["Po", "Yes"]}, {"list_name": "yn", "name": "2", "label": ["Jo", "No"]}]
    return survey, choices, [{"style": "theme-grid no-text-transform"}]


def names(survey):
    return [r["name"] for r in survey]


def test_everything_is_on_by_default():
    s, c, st = FC.add(*form(), lang_codes=("sq", "en"), skip=SKIP)
    by = {r["name"]: r for r in s}
    assert by["gps_start"]["type"] == "start-geopoint" and by["deviceid"]["type"] == "deviceid"
    assert by["audit"]["type"] == "audit" and "track-changes=true" in by["audit"]["parameters"]
    assert "identify-user=true" in by["audit"]["parameters"] and "track-changes-reasons=on-form-edit" in by["audit"]["parameters"]
    assert by["t_core_start"]["trigger"] == "${A1}" and by["t_core_start"]["calculation"] == "coalesce(${t_core_start}, now())"
    assert by["t_core_end"]["trigger"] == "${B2}" and by["t_core_end"]["calculation"] == "now()"
    assert by["t_section_1_start"]["trigger"] == "${A1}" and by["t_section_1_end"]["trigger"] == "${A2}"
    assert by["t_section_2_start"]["trigger"] == "${B1}" and by["t_section_2_end"]["trigger"] == "${B2}"
    assert {k: by[k]["trigger"] for k in ("gps_consent", "gps_mid", "gps_last")} == {"gps_consent": "${A1}", "gps_mid": "${A2}", "gps_last": "${B2}"}
    assert by["ubo_bc_pick"]["calculation"] == "once(selected-at('A1 B1', int(random() * 2)))"
    assert by["ubo_pick"]["calculation"] == "once(int(random() * 4) + 1)" and by["ubo_obs_2"]["label"] == ["Çfarë ngjyre ka dera kryesore ose porta?",
                                                                                                         "What colour is the main door or gate?"]
    assert st[0]["style"] == "theme-grid no-text-transform pages"
    assert by["section_1"]["appearance"] == "field-list"
    assert "appearance" not in by["section_2"], "a section with a repeat is not one page"
    assert {x["list_name"] for x in c} >= {"ubo_door_colour", "ubo_yes_no"}


def test_the_gps_the_interviewer_enters_stays_as_it_was():
    s, _, _ = FC.add(*form(), lang_codes=("sq", "en"), skip=SKIP)
    gps = next(r for r in s if r["name"] == "GPS")
    assert gps == {"type": "geopoint", "name": "GPS", "label": ["GPS", "GPS"], "required": "true"}


def test_the_interviewer_and_the_closing_contact_rows_are_never_triggers():
    s, _, _ = FC.add(*form(), lang_codes=("sq", "en"), skip=SKIP)
    triggers = {r.get("trigger") for r in s if r.get("trigger")}
    assert not {"${Anketuesi_ja}", "${emri_mbiemri}", "${age}"} & triggers


def test_each_switch_turns_its_rows_off():
    off = {k: False for k in FC.OPTIONS}
    s, c, st = FC.add(*form(), lang_codes=("sq", "en"), opts=off, skip=SKIP)
    assert names(s) == names(form()[0]) and st == form()[2] and len(c) == 2
    s, _, _ = FC.add(*form(), lang_codes=("sq", "en"), opts={"bg_points": False}, skip=SKIP)
    assert not {"gps_consent", "gps_mid", "gps_last"} & set(names(s)) and "gps_start" in names(s)


def test_a_row_the_form_already_has_is_not_added_twice_and_the_input_is_unchanged():
    survey, choices, settings = form()
    survey.insert(2, {"type": "start-geopoint", "name": "my_start"})
    before = [dict(r) for r in survey]
    s, _, _ = FC.add(survey, choices, settings, lang_codes=("sq", "en"), skip=SKIP)
    assert survey == before
    assert [r["type"] for r in s].count("start-geopoint") == 1
    s2, c2, st2 = FC.add(s, choices, settings, lang_codes=("sq", "en"), skip=SKIP)
    assert names(s2) == names(s), "running it twice adds nothing"


def test_one_language_and_a_language_without_texts():
    s, _, _ = FC.add(*form(), lang_codes=("sr",), skip=SKIP)
    assert next(r for r in s if r["name"] == "ubo_obs_1")["label"] == ["Koliko spratova ima zgrada?"]
    s, _, _ = FC.add(*form(), lang_codes=("de",), skip=SKIP)
    assert next(r for r in s if r["name"] == "ubo_obs_1")["label"] == ["Sa kate ka ndërtesa?"], "Albanian when there is no text for the language"


def test_a_short_form_gets_no_half_way_point():
    survey = [{"type": "start", "name": "start"}, {"type": "select_one yn", "name": "q1", "label": ["Q1"]}, {"type": "text", "name": "q2", "label": ["Q2"]}]
    s, _, _ = FC.add(survey, [], [], skip=SKIP)
    assert "gps_mid" not in names(s) and "gps_last" in names(s)


def test_pyxform_compiles_the_form():
    pytest.importorskip("pyxform")
    import pandas as pd
    from pyxform.xls2xform import convert
    s, c, st = FC.add(*form(), lang_codes=("sq", "en"), skip=SKIP)
    cols = {"sq": "Albanian (sq)", "en": "English (en)"}

    def loc(rows):
        out = []
        for r in rows:
            n = {}
            for k, v in r.items():
                if k in ("label", "constraint_message"):
                    for code, x in zip(("sq", "en"), v if isinstance(v, list) else [v, v]):
                        n["%s::%s" % (k, cols[code])] = x
                else:
                    n[k] = v
            out.append(n)
        return out
    choices = c + [{"list_name": "anketuesit_list", "name": "1", "label": ["Një", "One"]}]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        pd.DataFrame(loc(s)).to_excel(w, sheet_name="survey", index=False)
        pd.DataFrame(loc(choices)).to_excel(w, sheet_name="choices", index=False)
        pd.DataFrame(st).to_excel(w, sheet_name="settings", index=False)
    buf.seek(0)
    xml = convert(xlsform=buf, file_type=".xlsx").xform
    assert 'odk:setgeopoint' in xml and 'ref="/data/gps_mid"' in xml and 'event="odk-instance-first-load"' in xml
    assert 'ref="/data/t_core_start"' in xml and 'selected-at' in xml and 'odk:track-changes="true"' in xml
    assert 'class="theme-grid no-text-transform pages"' in xml or 'theme-grid no-text-transform pages' in xml
    assert '<odk:setgeopoint ref="/data/gps_gate_pt" event="xforms-value-changed"/>' in xml and 'nodeset="/data/ubo_loc_end/gps_gate"' in xml


def test_the_location_gate_blocks_only_when_no_point_the_form_took_holds_a_position():
    """Owner, 13 Dec 2026: "i dont want it when gps doesnt work, i want it when it's turned off, the form not to work"."""
    s, c, _ = FC.add(*form(), lang_codes=("sq", "en"), skip=SKIP)
    by = {r["name"]: r for r in s}
    gate = by["gps_gate"]
    assert names(s)[-5:] == ["ubo_loc_end", "gps_gate", "gps_gate_wait", "gps_gate_ok", "ubo_loc_end"] and gate["type"] == "select_multiple ubo_loc_on" and gate["required"] == "true"
    assert gate["constraint"] == ("not(starts-with(${deviceid}, 'collect:')) or ${gps_start} != '' or ${gps_consent} != '' or ${gps_mid} != '' or ${gps_last} != '' or ${gps_gate_pt} != '' or "
                                  "(${gps_gate_t} != '' and decimal-date-time(now()) - decimal-date-time(${gps_gate_t}) > 120 div 86400)")
    assert by["gps_gate_t"] == {"type": "calculate", "name": "gps_gate_t", "calculation": "coalesce(${gps_gate_t}, now())", "trigger": "${gps_gate}"}
    assert "Two minutes after the first tick" in gate["constraint_message"][1]
    assert by["gps_gate_pt"] == {"type": "background-geopoint", "name": "gps_gate_pt", "trigger": "${gps_gate}"}
    assert gate["constraint_message"][0].startswith("Vendndodhja është e fikur") and "step outside" in gate["constraint_message"][1]
    assert [x["name"] for x in c if x["list_name"] == "ubo_loc_on"] == ["on"]
    order = names(s)
    assert order.index("ubo_loc_warn") == order.index("A1") + 1
    assert by["ubo_loc_warn"]["relevant"] == "${gps_start} = '' and ${gps_consent} = ''" and "constraint" not in by["ubo_loc_warn"]


def test_the_location_gate_has_its_own_switch_and_needs_the_opened_point():
    s, _, _ = FC.add(*form(), lang_codes=("sq", "en"), opts={"location_gate": False}, skip=SKIP)
    assert not {"gps_gate", "gps_gate_pt", "ubo_loc_warn"} & set(names(s))
    s, _, _ = FC.add(*form(), lang_codes=("sq", "en"), opts={"start_point": False, "bg_points": False}, skip=SKIP)
    assert "gps_gate" not in names(s), "no point the form takes by itself at the start: nothing to read"


def test_the_form_opens_with_the_location_box():
    """Owner, 13 Dec 2026: "Can the form actually at the start when it opens on the browser say that in order to fill location/gps has to be
    turned on if it's off"."""
    s, _, _ = FC.add(*form(), lang_codes=("sq", "en"), skip=SKIP)
    order = names(s)
    box = s[order.index("gps_open")]
    assert order.index("gps_open_pt") < order.index("gps_open") < order.index("GPS")
    assert box["constraint"] == ("not(starts-with(${deviceid}, 'collect:')) or ${gps_start} != '' or ${gps_open_pt} != '' or "
                                 "decimal-date-time(now()) - decimal-date-time(${start}) > 120 div 86400")
    assert box["label"][0].startswith("Për të plotësuar") and "two minutes" in box["constraint_message"][1]
    s, _, _ = FC.add(*form(), lang_codes=("sq", "en"), opts={"location_gate": False}, skip=SKIP)
    assert "gps_open" not in names(s)


def test_a_web_form_blocks_on_the_looking_note_so_a_phone_with_location_on_never_sees_location_is_off():
    """Owner's real-phone test, 13 Dec 2026 ("Even though location is on" / "But i can proceed"): Enketo checks a box at the tick, before the
    location arrives, and not again until Next; the block sits on a note shown only while no point has arrived. KoboCollect keeps it on the box."""
    s, _, _ = FC.add(*form(), lang_codes=("sq", "en"), skip=SKIP)
    by = {r["name"]: r for r in s if r["type"] != "end_group"}
    for box, points in (("gps_open", "(${gps_start} != '' or ${gps_open_pt} != '')"),
                        ("gps_gate", "(${gps_start} != '' or ${gps_consent} != '' or ${gps_mid} != '' or ${gps_last} != '' or ${gps_gate_pt} != '')")):
        look, found = by[box + "_wait"], by[box + "_ok"]
        assert look["type"] == found["type"] == "note" and look["calculation"] == "'…'"
        assert look["relevant"] == "${%s} != '' and not%s" % (box, points) and found["relevant"] == "${%s} != '' and %s" % (box, points)
        assert look["constraint"] == "starts-with(${deviceid}, 'collect:') or " + by[box]["constraint"].split(" or ", 1)[1]
        assert look["label"][1].startswith("Looking for the location") and found["label"][0] == "Vendndodhja u gjet. Mund të vazhdoni."
    assert by["ubo_loc_open"]["appearance"] == by["ubo_loc_end"]["appearance"] == "field-list"
    assert not any(n.startswith("t_ubo_loc") for n in names(s)), "the boxes' screens get no section time stamps"


def test_the_gate_adds_a_device_id_when_the_form_has_none():
    s, _, _ = FC.add(*form(), lang_codes=("sq", "en"), opts={"device_id": False}, skip=SKIP)
    assert [r["name"] for r in s if r["type"] == "deviceid"] == ["deviceid"]
    assert next(r for r in s if r["name"] == "gps_gate")["constraint"].startswith("not(starts-with(${deviceid}, 'collect:'))")
