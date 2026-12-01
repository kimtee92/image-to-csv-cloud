"""Unit tests for app/timekeeping.py, run by Cloud Build (preflight step).

Each test is a rule DPAM confirmed (Dom, 23 Nov 2026) or a day from their answer
key, written with made-up names. Plain asserts:
    python3 ci/test_timekeeping.py
"""
from __future__ import annotations

import pathlib
import sys
from datetime import date

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "app"))
import timekeeping as tk  # noqa: E402
from timekeeping import DayInput  # noqa: E402

D = date(2026, 11, 10)


def day(schedule, t_in, t_out, tag="", when=D):
    return tk.calculate_day(DayInput(when, schedule, t_in, t_out, tag))


def test_schedule_short_forms():
    """'12-10' = 12:00-22:00; 1-6 are PM; long forms are read as written."""
    cases = {"12-10": (720, 1320), "9-7": (540, 1140), "10-8": (600, 1200),
             "11-9": (660, 1260), "1-11": (780, 1380), "12:00-22:00": (720, 1320),
             "13:00-23:00": (780, 1380), "12:30-22:30": (750, 1350), "9AM-7PM": (540, 1140)}
    for text, (start, end) in cases.items():
        s = tk.parse_schedule(text)
        assert (s.kind, s.start, s.end) == ("shift", start, end), (text, s)
        assert not s.written_end_mismatch, text
    assert tk.parse_schedule("10-6").written_end_mismatch      # 10:00 + 10 hrs is 20:00, not 6
    for text in ("RD", "rta", "med.cert", "absent", "back out", "-", ""):
        assert tk.parse_schedule(text).start is None, text


def test_regular_day():
    r = day("10-8", "10:00", "20:00")
    assert r.columns["DAYS"] == 1 and r.late == 0 and r.undertime == 0 and r.ot == 0
    assert not r.flags, r.flags


def test_dom_late_and_short_is_120():
    """Dom #2: 10-8, in 11:00, out 20:00 = 1 day, 60 late + 60 short = 120 mins."""
    r = day("10-8", "11:00", "20:00")
    assert r.columns["DAYS"] == 1
    assert (r.late, r.undertime, r.columns["UT"]) == (60, 60, 120)


def test_leaving_early_is_undertime():
    r = day("10-8", "10:00", "19:15")
    assert (r.late, r.undertime) == (0, 45)


def test_early_in_is_not_ot_or_credit():
    """24 Chicken: time before the scheduled start is not OT (Dom #5)."""
    r = day("10-8", "9:00", "20:00")
    assert r.ot == 0 and r.undertime == 0 and r.late == 0


def test_ot_half_hour_minimum_and_steps():
    """Dom #3: OT from 0.5 hr, then 0.5-hr steps, rounded down."""
    assert day("10-8", "10:00", "20:20").ot == 0
    assert day("10-8", "10:00", "20:30").ot == 30
    assert day("10-8", "10:00", "20:40").ot == 30
    assert day("10-8", "10:00", "21:00").columns["REG. OT"] == 1.0


def test_ot_before_10pm_is_regular():
    """Answer key, 28 Oct: 11-9, out 22:00 = 1 hr REG. OT and no NDF OT."""
    r = day("11-9", "11:00", "22:00")
    assert r.columns["REG. OT"] == 1.0 and r.columns["NDF OT"] == 0


def test_ot_after_10pm_is_ndf_ot():
    """Answer key, 29 Oct: 12-10, out 23:00 = 1 hr NDF OT, no REG. OT."""
    r = day("12-10", "12:00", "23:00")
    assert r.columns["NDF OT"] == 1.0 and r.columns["REG. OT"] == 0


def test_out_after_midnight():
    """Rules sheet: shift ending 12:00 AM, out 2:00 AM = 2 hrs NDF OT."""
    r = day("2-12", "14:00", "2:00")
    assert r.schedule.end == 24 * 60
    assert r.columns["NDF OT"] == 2.0 and r.columns["NDF"] == 2.0   # 22:00-24:00 inside the shift


def test_night_inside_shift_is_ndf():
    """Answer key: 1-11 (13:00-23:00) = 1 hr NDF."""
    r = day("1-11", "13:00", "23:00")
    assert r.columns["NDF"] == 1.0 and r.columns["NDF OT"] == 0


def test_ndf_in_half_hour_steps():
    """DPAM template, 24 Nov (settles the open item): NDF counts in 30-min steps, no 1-hr minimum."""
    r = day("12:30-22:30", "12:30", "22:30")
    assert r.nd == 30


def test_tag_routes_hours_only_to_its_columns():
    """Matrix + Dom #4: SH hours go to the SPL. HOL. columns only; DAYS still counts the day."""
    r = day("12-10", "12:00", "23:00", tag="SH")
    assert r.columns["DAYS"] == 1 and r.columns["SPL. HOL."] == 1
    assert r.columns["SPL. HOL. NDF OT"] == 1.0
    assert "NDF OT" not in r.columns and "REG. OT" not in r.columns


def test_sh_ot_half_hour():
    """Answer key, 2 Nov: SH day on 10-8, out 20:30 = 0.5 hr SPL. HOL. OT."""
    assert day("10-8", "10:00", "20:30", tag="SH").columns["SPL. HOL. OT"] == 0.5


def test_shwdo_and_legacy_tag():
    """SHWDO routes to SPL. HOL. / WDO; the template's old SPL/WD means the same."""
    for tag in ("SHWDO", "SPL/WD"):
        r = day("10-8", "10:00", "20:00", tag=tag)
        assert r.columns["SPL. HOL. / WDO"] == 1 and r.columns["DAYS"] == 1, tag


def test_non_shift_values_earn_nothing():
    for text in ("RD", "rta", "med.cert", "absent", "back out", "-", ""):
        r = day(text, None, None)
        assert not r.worked and not r.columns, text


def test_rd_with_times_is_suggested_wdo():
    """Dom #7: time entries on an RD day -> suggest WDO."""
    r = day("RD", "10:00", "20:00")
    assert r.suggested_tag == "WDO" and r.columns["WDO"] == 1 and r.columns["DAYS"] == 1
    assert any("suggested WDO" in f for f in r.flags)


def test_flags():
    assert any("mins off" in f for f in day("10-8", "11:00", "20:00").flags)   # catches a misread 10:00
    assert any("time out" in f for f in day("10-8", "10:00", None).flags)
    assert any("half a day" in f for f in day("10-8", "10:00", "14:00").flags)
    assert any("OT or make-up" in f for f in day("10-8", "11:00", "21:00").flags)


def test_ulh_rest_day_before_holiday():
    """Dom #8: LH Monday, RD Sunday, worked Saturday -> ULH 1; absent Saturday -> 0."""
    sat, sun, mon = date(2026, 8, 29), date(2026, 8, 30), date(2026, 8, 31)
    worked = [DayInput(sat, "10-8", "10:00", "20:00"), DayInput(sun, "RD"), DayInput(mon, "10-8")]
    r = tk.calculate_employee("A", worked, legal_holidays={mon})
    assert r.totals["U.LEG. HOL."] == 1 and r.totals["DAYS"] == 1
    absent = [DayInput(sat, "absent"), DayInput(sun, "RD"), DayInput(mon, "10-8")]
    assert tk.calculate_employee("B", absent, legal_holidays={mon}).totals["U.LEG. HOL."] == 0


def test_peak24_shift_from_time_in():
    """Peak 24 has no schedule column: in by 9:30 -> 9-7, by 10:30 -> 10-8, ..."""
    r = tk.calculate_day(DayInput(D, "", "10:05", "20:00"), tk.PEAK_24)
    assert (r.schedule.start, r.schedule.end) == (600, 1200)
    # template: Late/UT is lateness only; a full 8 hrs from the start credits the whole day
    assert r.late == 5 and r.undertime == 0 and r.columns["DAYS"] == 1


def test_employee_totals_add_up():
    days = [DayInput(date(2026, 11, d), "10-8", "10:00", "21:00") for d in (3, 4)]
    days.append(DayInput(date(2026, 11, 5), "RD"))
    t = tk.calculate_employee("C", days).totals
    assert t["DAYS"] == 2 and t["REG. OT"] == 2.0 and t["UT"] == 0
    assert list(t) == tk.COLUMNS


def test_template_cells_units():
    """Phase 3: values in the 24 Chicken template's own units (10-hr day, hours/24, minutes/1440)."""
    from clients import TEMPLATES
    comp = TEMPLATES["chicken24"]["computed"]
    c = tk.template_cells(day("10-8", "10:00", "21:00"), comp)
    assert abs(c["O"] - 600 / 1440) < 1e-12 and abs(c["P"] - 1 / 24) < 1e-12
    assert abs(c["N"] - 660 / 1440) < 1e-12 and c["AP"] == "10:00-20:00" and c["AQ"] == ""
    assert c["AN"] == 0 and c["W"] == 0
    sh = tk.template_cells(day("10-8", "10:00", "20:30", tag="SH"), comp)
    assert abs(sh["W"] - 600 / 1440) < 1e-12 and abs(sh["O"] - 600 / 1440) < 1e-12
    assert abs(sh["X"] - 0.5 / 24) < 1e-12 and sh["P"] == 0 and sh["AQ"] == "SH"
    late = tk.template_cells(day("10-8", "11:00", "20:00"), comp)
    assert abs(late["AN"] - 120 / 1440) < 1e-12
    off = tk.template_cells(day("RD", None, None), comp)
    assert off["O"] == 0 and off["AP"] == "" and off["AQ"] == ""
    assert set(comp.values()) - {"_hours", "_schedule", "_tag"} == set(tk.COLUMNS)


def test_holiday_calendar():
    """Proclamation 1006 (2026) and 1427 (2027)."""
    import holidays as hol
    assert hol.holiday(date(2026, 11, 1))[0] == hol.SPECIAL
    assert hol.holiday(date(2026, 11, 2))[0] == hol.SPECIAL          # additional special day
    assert hol.holiday(date(2026, 11, 30))[0] == hol.REGULAR
    assert hol.holiday(date(2026, 8, 31))[0] == hol.REGULAR          # last Monday of August
    assert hol.holiday(date(2027, 8, 30))[0] == hol.REGULAR
    assert hol.holiday(date(2026, 2, 25)) is None                    # special WORKING day
    assert date(2026, 12, 25) in hol.legal_holidays()


def suggest(days):
    return tk.suggest_tags(days)


def test_suggest_calendar_holidays():
    nov1, nov30 = date(2026, 11, 1), date(2026, 11, 30)
    s = suggest([DayInput(nov1, "12-10", "12:00", "22:00"), DayInput(nov30, "10-8", "10:00", "20:00")])
    assert (s[nov1].tag, s[nov1].sure) == ("SH", True)
    assert (s[nov30].tag, s[nov30].sure) == ("LH", True)


def test_suggest_holiday_on_rest_day():
    nov1 = date(2026, 11, 1)
    assert suggest([DayInput(nov1, "RD", "10:00", "20:00")])[nov1].tag == "SHWDO"
    assert suggest([DayInput(nov1, "10-8", "10:00", "20:00", remarks="WDO")])[nov1].tag == "SHWDO"


def test_suggest_wdo():
    d = date(2026, 11, 5)
    assert (suggest([DayInput(d, "RD", "9:00", "19:00")])[d].tag, True) == ("WDO", True)
    s = suggest([DayInput(d, "9-7", "9:00", "19:00", remarks="WDO")])[d]   # handwritten on the scan
    assert (s.tag, s.sure) == ("WDO", True)


def test_suggest_hints_are_not_applied():
    d = date(2026, 11, 5)
    s = suggest([DayInput(d, "9-7", "9:00", "19:00", remarks="SPL")])[d]
    assert (s.tag, s.sure) == ("SH", False) and "local holiday" in s.reason
    assert suggest([DayInput(d, "9-7", "9:00", "19:00", holiday_pay="180")])[d].sure is False
    r = tk.review_employee("D", [DayInput(d, "9-7", "9:00", "19:00", remarks="SPL")])
    assert r.tags[d] == "" and r.employee.totals["SPL. HOL."] == 0


def test_suggest_rest_day_pattern_hint():
    """Worked on a weekday that was RD the week before, with an unreadable mark: a hint."""
    thu1, thu2 = date(2026, 10, 29), date(2026, 11, 5)
    s = suggest([DayInput(thu1, "RD"), DayInput(thu2, "9-7", "9:00", "19:00", remarks="NDP")])
    assert (s[thu2].tag, s[thu2].sure) == ("WDO", False)
    # Without anything written on the row the pattern alone is noise (rosters move).
    assert thu2 not in suggest([DayInput(thu1, "RD"), DayInput(thu2, "9-7", "9:00", "19:00")])
    # Readable marks (OT, NDF) are not a reason either.
    assert thu2 not in suggest([DayInput(thu1, "RD"), DayInput(thu2, "9-7", "9:00", "20:00", remarks="1 OT")])


def test_review_confirmed_tag_wins():
    nov1 = date(2026, 11, 1)
    days = [DayInput(nov1, "10-8", "10:00", "20:00")]
    assert tk.review_employee("E", days).employee.totals["SPL. HOL."] == 1
    r = tk.review_employee("E", days, confirmed={nov1: "SHWDO"})
    assert r.employee.totals["SPL. HOL. / WDO"] == 1 and r.employee.totals["SPL. HOL."] == 0


def test_review_ulh_from_calendar():
    """31 Aug 2026 (regular holiday, Monday): rest day Sunday, worked Saturday -> ULH."""
    days = [DayInput(date(2026, 8, 29), "10-8", "10:00", "20:00"),
            DayInput(date(2026, 8, 30), "RD"), DayInput(date(2026, 8, 31), "10-8")]
    assert tk.review_employee("F", days).employee.totals["U.LEG. HOL."] == 1


def test_parse_date_forms():
    for text in ("10/26/26", "10/26/2026", "2026-10-26", "Oct 26, 2026", "10-26-26"):
        assert tk.parse_date(text) == date(2026, 10, 26), text
    assert tk.parse_date("10/26", 2026) == date(2026, 10, 26)
    assert tk.parse_date("TOTAL") is None


def test_day_from_row_layouts():
    """In/out sheet slots and DTR (morning/afternoon/evening) slots both give in + last out."""
    a = tk.day_from_row({"date": "11/5/26", "schedule": "9-7", "time_in": "9:00",
                         "time_out": "19:00", "remarks": "WDO", "holiday_pay": "180"})
    assert (a.time_in, a.time_out, a.remarks, a.schedule) == ("9:00", "19:00", "WDO", "9-7")
    b = tk.day_from_row({"date": "11/5/26", "m_in": "9:00", "m_out": "13:00", "a_in": "14:00",
                         "a_out": "18:00", "e_in": "", "e_out": "19:00"})
    assert (b.time_in, b.time_out) == ("9:00", "19:00")
    assert tk.day_from_row({"date": "", "time_in": "9:00"}) is None


def test_marks_found_in_number_columns():
    """Real scans: handwriting lands in HOLIDAY PAY / OT HRS; an allowance '60' lands in REMARKS."""
    d = tk.day_from_row({"date": "11/1/26", "schedule": "10-8", "time_in": "10:00", "time_out": "20:00",
                         "holiday_pay": "WDO | 180", "remarks": "60"})
    assert "WDO" in d.remarks and "60" not in d.remarks and d.holiday_pay == "180"
    assert tk.suggest_tags([d])[d.date].tag == "SHWDO"
    plain = tk.day_from_row({"date": "11/5/26", "time_in": "9:00", "time_out": "19:00", "remarks": "50"})
    assert plain.remarks == ""


def test_dotted_schedule():
    """'11.9' is how a smudged '11-9' comes back."""
    for text in ("11.9", "11:9", "11 . 9"):
        s = tk.parse_schedule(text)
        assert (s.kind, s.start, s.end) == ("shift", 660, 1260), text
    assert tk.parse_schedule("12:30").kind == "unreadable"      # a clock time, not a schedule


def test_misread_schedule_start_taken_from_end():
    """Real scan: a tick through '12-10' read as '17-10'. The end (22:00) fixes the start."""
    s = tk.parse_schedule("17-10")
    assert (s.start, s.end, s.repaired_from_end) == (720, 1320, True)
    r = day("17-10", "12:00", "22:00")
    assert r.columns["UT"] == 0 and any("from its end" in f for f in r.flags)



def test_tick_before_schedule():
    """24 Chicken, 24 Nov: a checker's tick before the schedule read as "-12-10"."""
    for text, start in (("-12-10", 720), ("- 9-7", 540), ("~10-8", 600), ("–12-10", 720)):
        s = tk.parse_schedule(text)
        assert (s.kind, s.start) == ("shift", start), (text, s)


def row(**kw):
    base = {"date": "10/29/26", "schedule": "11-9", "time_in": "11:00", "time_out": "21:00",
            "break_hrs": "2", "normal": "8", "ot_hrs": "600", "holiday_pay": "", "holiday_ot": "",
            "total": "600", "net_total": "600", "remarks": ""}
    base.update(kw)
    return tk.day_from_row(base)


def test_ot_the_sheet_does_not_show_is_flagged():
    """24 Chicken, 24 Nov: time out read 22:00 for a printed 21:00. The sheet's own
    columns show no OT that day (only the day's pay, 600), so say so."""
    misread = tk.calculate_day(row(time_out="22:00"))
    assert misread.ot == 60 and any("sheet shows no OT" in f for f in misread.flags), misread.flags
    # a real OT day: the sheet prints the hour and its pay (cells shifted as read)
    real = tk.calculate_day(row(time_out="22:00", ot_hrs="600", holiday_pay="1",
                                holiday_ot="93.75", total="693.75", net_total="693.75"))
    assert not any("sheet shows no OT" in f for f in real.flags), real.flags
    # holiday + OT day read with its pay in TOTAL's place: totals disagree, so no flag
    shifted = tk.calculate_day(row(time_out="22:00", ot_hrs="", total="273.75", net_total="873.75"))
    assert not any("sheet shows no OT" in f for f in shifted.flags), shifted.flags
    # an OT mark written on the row is enough too
    marked = tk.calculate_day(row(time_out="22:00", remarks="1 OT"))
    assert not any("sheet shows no OT" in f for f in marked.flags), marked.flags
    # no printed totals at all (another layout): no opinion
    bare = tk.calculate_day(row(time_out="22:00", total="", net_total="", ot_hrs=""))
    assert not any("sheet shows no OT" in f for f in bare.flags), bare.flags


def test_hours_in_holiday_pay_is_not_a_holiday_hint():
    """24 Chicken, 24 Nov: "1" (OT hours) slid into HOLIDAY PAY and hinted SH on 3 days."""
    d = row(date="10/28/26", time_out="22:00", holiday_pay="1", holiday_ot="93.75",
            total="693.75", net_total="693.75")
    assert date(2026, 10, 28) not in tk.suggest_tags([d])
    pay = row(date="10/28/26", holiday_pay="180", total="780", net_total="780")
    assert tk.suggest_tags([pay])[date(2026, 10, 28)].tag == "SH"


def test_single_punch_at_shift_start_is_the_time_in():
    """24 Chicken, 2 Nov: "9-7" came back as TIME IN "" and TIME OUT "9:00". The one
    punch is the time in; with 8 NORMAL hrs printed, the day ends at the scheduled end."""
    d = row(date="11/2/26", schedule="9-7", time_in="", time_out="9:00")
    assert (d.time_in, d.time_out) == ("9:00", "19:00"), d
    r = tk.calculate_day(d)
    assert r.worked and any("time out not read" in f for f in r.flags), r.flags
    nothing_printed = row(date="11/2/26", schedule="9-7", time_in="", time_out="9:00", normal="0")
    assert (nothing_printed.time_in, nothing_printed.time_out) == ("9:00", None)
    late_out = row(date="11/2/26", schedule="9-7", time_in="", time_out="19:00")
    assert (late_out.time_in, late_out.time_out) == (None, "19:00")   # not at the start: left alone


def test_review_keeps_what_was_read_off_the_sheet():
    """The review step re-tags each day; it once rebuilt the day and lost the OT check."""
    d = row(date="11/4/26", schedule="12-10", time_in="12:00", time_out="24:00")
    res = tk.review_employee("Test", [d])
    flags = [f for x in res.employee.days for f in x.flags]
    assert any("sheet shows no OT" in f for f in flags), flags


def _from_main(*names):
    """Functions/constants from app/main.py without importing it (CI has no FastAPI)."""
    import ast
    import re
    from typing import Any
    src = (ROOT / "app" / "main.py").read_text(encoding="utf-8")
    ns = {"re": re, "Any": Any}
    for node in ast.parse(src).body:
        target = (node.name if isinstance(node, ast.FunctionDef) else
                  getattr(node.targets[0], "id", None) if isinstance(node, ast.Assign) else None)
        if target in names:
            exec(ast.get_source_segment(src, node), ns)
    return ns


def test_row_read_one_column_right_is_moved_back():
    """24 Chicken, 2 Nov: an SPL bracket made the model add a blank cell, so the time
    in came back under TIME OUT and the time out under BREAK."""
    ns = _from_main("INOUT_SLOTS", "_inout_unshift")
    shifted = ["11/2/26", "monday", "-9-7", "", "9:00", "19:00", "2", "8", "", "180", "780", "",
               "780", "SPL"]
    flags = ns["_inout_unshift"]([shifted])
    assert shifted[3:8] == ["9:00", "19:00", "2", "8", ""] and shifted[-1] == "SPL", shifted
    assert len(flags) == 1 and flags[0]["row"] == 0
    for fine in (["11/3/26", "tuesday", "12-10", "12:00", "22:00", "2", "8", "", "", "", "600", "",
                  "600", ""],
                 # BREAK printed as a time on another form, with a missing time in: not a shift
                 ["11/3/26", "tuesday", "12-10", "", "22:00", "1:00", "8", "", "", "", "600", "",
                  "600", ""]):
        before = list(fine)
        assert ns["_inout_unshift"]([fine]) == [] and fine == before, fine


def test_ot_mark_written_without_a_space():
    d = row(time_out="22:00", remarks="1OT")
    assert not any("sheet shows no OT" in f for f in tk.calculate_day(d).flags)


def test_wdo_read_one_letter_off():
    """24 Chicken, 24 Nov: a handwritten WDO came back as "WDD" on a holiday and on a
    Sunday, so the holiday lost its WDO and the Sunday its tag."""
    hol = row(date="11/1/26", schedule="10-8", time_in="10:00", time_out="20:00", remarks="WDD | 180",
              holiday_pay="180", total="780", net_total="780")
    sun = row(date="11/8/26", schedule="10-8", time_in="10:00", time_out="20:00", remarks="WDD")
    s = tk.suggest_tags([hol, sun])
    assert (s[date(2026, 11, 1)].tag, s[date(2026, 11, 8)].tag) == ("SHWDO", "WDO"), s
    assert "read as 'WDD'" in s[date(2026, 11, 8)].reason and s[date(2026, 11, 8)].sure
    for other in ("NDF", "OT", "SPL", "NDD-1", "WD", "WDOT"):
        assert "WDO" not in tk._marks(other), other


def test_no_schedule_column_takes_the_shift_from_the_time_in():
    """Aug 2026 Oppa Foods forms have no SCHEDULE column; DPAM's template takes the shift
    from the time in (10:03 -> 10-8, 3 mins late), as Peak 24 always does."""
    r = tk.calculate_day(row(schedule="", time_in="10:03", time_out="20:00"))
    assert (r.schedule.start, r.late, r.undertime, r.columns["DAYS"]) == (600, 3, 0, 1), r
    assert not r.flags, r.flags
    written = tk.calculate_day(row(schedule="10-8", time_in="11:00", time_out="20:00"))
    assert written.late + written.undertime == 120          # a written schedule keeps Dom's rule #2


def test_half_hour_late_on_a_ladder_shift():
    """Aug 2026: 10:30 in is the 10-8 shift, 30 mins late; this once crashed the whole batch
    (the "off the start" check looked up a field the schedule doesn't have)."""
    r = tk.calculate_day(DayInput(D, "", "10:30", "20:00"), tk.PEAK_24)
    assert (r.schedule.start, r.late, r.columns["UT"]) == (600, 30, 30)
    assert r.flags == ["30 mins late (10:30): check the time in on the scan"], r.flags
    both = tk.calculate_day(DayInput(D, "", "10:10", "21:30"), tk.PEAK_24)   # DPAM key: 10 late + 1.5 OT
    assert (both.late, both.ot) == (10, 90) and not both.flags, both.flags
    far = tk.calculate_day(DayInput(D, "", "15:00", "23:00"), tk.PEAK_24)   # past the ladder
    assert far.schedule.start == 540 and any("mins off the 9:00 start" in f for f in far.flags)


def test_short_day_is_a_day_with_undertime():
    """DPAM, 1 Dec (sample DTR, Nov 18): sched 11-9, 11:00-13:00, break 0 -> 1 day and
    360 mins Late/UT (8 working hrs - 2 worked). Before, the ladder credited 0.25 day."""
    for sched, profile in (("11-9", tk.CHICKEN_24), ("", tk.CHICKEN_24), ("11-9", tk.PEAK_24)):
        for brk in (0, None):                      # printed 0, or blank: a 2-hr day gets no break
            r = tk.calculate_day(DayInput(D, sched, "11:00", "13:00", break_minutes=brk), profile)
            assert (r.columns["DAYS"], r.columns["UT"], r.break_minutes) == (1, 360, 0), (sched, brk, r)
            assert r.regular == 120 and any("half a day or more" in f for f in r.flags), r.flags
            assert (brk is None) == any("no break counted" in f for f in r.flags), r.flags
    # the coordinator says they did take the 2-hr break: 8 + 2 hrs of shift, 2 hrs worked
    r = tk.calculate_day(DayInput(D, "11-9", "11:00", "13:00", break_minutes=120))
    assert r.columns["UT"] == 480 and any("break of 2 hrs on a 2-hr day (usually none)" in f
                                          for f in r.flags), r.flags


def test_break_hours_move_the_end_of_regular_time():
    """DPAM, 1 Dec (sample DTR, Nov 13): sched 11-10, 11:00-22:00, break cut to 1 hr ->
    8 regular + 2 OT (the default 2-hr break gives 1 OT)."""
    one = tk.calculate_day(DayInput(D, "11-10", "11:00", "22:00", break_minutes=60))
    assert (one.ot, one.regular, one.columns["UT"], one.columns["DAYS"]) == (120, 480, 0, 1), one
    assert any("break of 1 hr on a 11-hr day (usually 2 hrs)" in f for f in one.flags), one.flags
    two = tk.calculate_day(DayInput(D, "11-10", "11:00", "22:00", break_minutes=120))
    assert (two.ot, two.regular) == (60, 480) and not any("break" in f for f in two.flags), two.flags
    # Oppa Foods, Nov 10: one read of the printed "2" came back "1" and made 1 hr of OT the
    # sheet doesn't show; the check names the break as well as the time out
    misread = tk.calculate_day(DayInput(D, "11-9", "11:00", "21:00", printed_ot=False, break_minutes=60))
    assert misread.ot == 60 and any("check the time out and the break" in f for f in misread.flags)
    assert tk.calculate_day(DayInput(D, "11-10", "11:00", "22:00")).ot == 60        # default 2 hrs
    # no break on a full day: 8 hrs of shift, then OT; leaving at 19:00 is on time
    none = tk.calculate_day(DayInput(D, "11-9", "11:00", "21:00", break_minutes=0))
    assert (none.ot, none.columns["UT"]) == (120, 0)
    assert tk.calculate_day(DayInput(D, "11-9", "11:00", "19:00", break_minutes=0)).columns["UT"] == 0
    # a short break on a short day still counts undertime against 8 hrs + the break
    r = tk.calculate_day(DayInput(D, "11-9", "11:00", "17:00", break_minutes=60))
    assert (r.regular, r.columns["UT"]) == (300, 180), r


def test_break_hours_move_night_and_holiday_hours():
    """Every column follows the break (DPAM, 1 Dec): a 1-hr break on the 14-24 shift ends
    regular time at 23:00, so 22-23 is NDF and 23-24 NDF OT; on an SH day they go to SH."""
    r = tk.calculate_day(DayInput(D, "", "14:00", "0:00", break_minutes=60), tk.PEAK_24)
    assert (r.nd, r.nd_ot, r.ot, r.columns["UT"]) == (60, 60, 0, 0), r
    full = tk.calculate_day(DayInput(D, "", "14:00", "0:00"), tk.PEAK_24)
    assert (full.nd, full.nd_ot) == (120, 0)
    sh = tk.calculate_day(DayInput(D, "12-10", "12:00", "22:00", tag="SH", break_minutes=60))
    assert sh.columns["SPL. HOL. OT"] == 1 and sh.columns["SPL. HOL."] == 1 and not sh.columns.get("REG. OT")
    wdo = tk.calculate_day(DayInput(D, "RD", "12:00", "22:00", break_minutes=0))
    assert wdo.tag == "WDO" and wdo.columns["WDO OT"] == 2 and wdo.columns["WDO"] == 1


def test_break_read_off_the_sheet():
    """BREAK (HR) feeds the day; a misread never sets a break."""
    good = {"2": 120, "2.00": 120, "1.5": 90, "1": 60, "0": 0, "1:00": 60, "0:30": 30}
    for text, minutes in good.items():
        assert tk.break_from_cell(text) == (minutes, None), text
    for text in ("", "-", "  ", None):
        assert tk.break_from_cell(text) == (None, None), text
    for text in ("21", "19:00", "2 | 1", "5", "WDO", "-2"):
        brk, note = tk.break_from_cell(text)
        assert brk is None and note and "BREAK read as" in note, (text, brk, note)
    d = tk.day_from_row({"date": "11/13/26", "schedule": "11-10", "time_in": "11:00",
                         "time_out": "22:00", "break_hrs": "1"})
    assert d.break_minutes == 60 and not d.notes
    bad = tk.day_from_row({"date": "11/13/26", "schedule": "11-10", "time_in": "11:00",
                           "time_out": "22:00", "break_hrs": "21"})
    assert bad.break_minutes is None and any("BREAK read as '21'" in n for n in bad.notes)
    # an unworked day's printed 0 or junk is not a check
    assert not tk.day_from_row({"date": "11/14/26", "schedule": "absent", "break_hrs": "21"}).notes
    # the review screen keeps the break when it applies tags
    res = tk.review_employee("Test", [d])
    assert res.employee.days[0].break_minutes == 60 and res.employee.days[0].ot == 120


def test_eleven_thirty_shift():
    """Oppa Foods, 9 Sep: 11:30-22:30 is the 11:30-21:30 shift in DPAM's results: on time,
    0.5 OT and 0.5 NDF OT."""
    r = tk.calculate_day(DayInput(D, "", "11:30", "22:30"), tk.PEAK_24)
    assert (r.schedule.start, r.late, r.ot, r.nd_ot) == (690, 0, 30, 30), r
    assert tk.calculate_day(DayInput(D, "", "11:10", "21:00"), tk.PEAK_24).schedule.start == 660


def test_two_pm_shift_runs_to_midnight():
    """Peak 24, 4 Sep: 14:00-0:00 is the new 14-24 shift: 2 hrs NDF inside it, no OT, not late."""
    r = tk.calculate_day(DayInput(D, "", "14:00", "0:00"), tk.PEAK_24)
    assert (r.schedule.start, r.schedule.end, r.late, r.ot, r.nd, r.nd_ot) == (840, 1440, 0, 0, 120, 0), r
    assert tk.calculate_day(DayInput(D, "", "14:00", "24:00"), tk.PEAK_24).nd == 120


def test_wdf_is_not_a_wdo():
    """A scrawled "NDF OT" came back as "WDF OT"; only the O may be misread."""
    assert "WDO" not in tk._marks("WDF OT") and "WDO" in tk._marks("WDD") and "WDO" in tk._marks("WD0")


def test_template_day_unit_follows_the_template():
    """DPAM's updated template totals day columns /8, the old one /10."""
    comp = {"O": "DAYS", "W": "SPL. HOL."}
    r = day("10-8", "10:00", "20:00", tag="SH")
    assert tk.template_cells(r, comp, day_minutes=480) == {"O": 480 / 1440, "W": 480 / 1440}


def test_rows_printed_with_a_stray_year():
    """24 Chicken, Nov 2026: a sheet printed "11/1/25" ... "11/9/25" among its 2026 rows.
    Read as written those days left the cut-off and lost the 1 Nov holiday."""
    dates = ["10/26/26", "10/27/26", "10/28/26", "10/29/26", "10/30/26", "10/31/26", "11/1/25",
             "11/2/25", "11/3/25", "11/4/25", "11/5/26", "11/6/25", "11/7/25", "11/8/26", "11/9/25",
             "11/10/26"]
    days = [row(date=x, schedule="10-8", time_in="10:00", time_out="20:00") for x in dates]
    fixed = tk.align_years(days)
    assert all(d.date.year == 2026 for d in fixed), [d.date for d in fixed]
    assert sum(any("printed with the year 2025" in n for n in d.notes) for d in fixed) == 7
    res = tk.review_employee("Test", fixed)
    nov1 = next(r for r in res.employee.days if r.date == date(2026, 11, 1))
    assert nov1.tag == "SH" and any("year 2025" in f for f in nov1.flags), (nov1.tag, nov1.flags)
    # a year that can't belong (a month away from the sheet's days) is left alone
    far = tk.align_years([row(date="10/26/26"), row(date="10/27/26"), row(date="3/1/25")])
    assert far[-1].date == date(2025, 3, 1)
    # nor is a row whose date in the sheet's year is already taken
    dup = tk.align_years([row(date="11/1/26"), row(date="11/2/26"), row(date="11/1/25")])
    assert dup[-1].date == date(2025, 11, 1)
    one_year = [row(date="11/1/26"), row(date="11/2/26")]
    assert tk.align_years(one_year) == one_year


def test_late_ut_entered_on_review():
    """DPAM, 24 Nov: an overbreak the times don't show is entered on the review screen and
    added to that day's Late/UT (Peak 24, 1 Sep: 4 mins)."""
    d = DayInput(date(2026, 9, 1), "", "12:00", "23:00")
    res = tk.review_employee("Test", [d, DayInput(date(2026, 9, 2), "", "12:00", "22:00")], tk.PEAK_24,
                             adjustments={date(2026, 9, 1): 4})
    day1 = res.employee.days[0]
    assert day1.columns["UT"] == 4 and day1.extra_ut == 4 and any("+4 min" in f for f in day1.flags)
    assert res.employee.totals["UT"] == 4 and res.employee.days[1].extra_ut == 0

if __name__ == "__main__":
    tests = [v for k, v in sorted(globals().items()) if k.startswith("test_")]
    failed = 0
    for t in tests:
        try:
            t()
            print(f"  ok    {t.__name__}")
        except AssertionError as exc:
            failed += 1
            print(f"  FAIL  {t.__name__}: {exc}")
    print(f"{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
