"""No-sales days (e.g. Thanksgiving): template copied onto the Day sheet.
Run: python tests/test_blank_day.py"""
import datetime as dt, logging, os, re, shutil, subprocess, sys, tempfile, zipfile, configparser
HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
sys.path.insert(0, PKG)
import dayreport as d

logging.basicConfig(level=logging.INFO)
WS = os.path.dirname(PKG)
TEMPLATE = os.path.join(WS, "dayreport", "mark_template_2026-10-26.xlsm")
if not os.path.exists(TEMPLATE):
    TEMPLATE = os.path.join(PKG, "mark_template_2026-10-26.xlsm")
XML = os.path.join(WS, "dayreport", "xml", "merged")
ENV = dict(os.environ, PYTHON_KEYRING_BACKEND="keyring.backends.null.Keyring",
           TWILIO_ACCOUNT_SID="", TWILIO_AUTH_TOKEN="", TWILIO_FROM="")
TODAY = dt.date.today()


def env_dir(extra_ini="", state_last=None):
    t = tempfile.mkdtemp(prefix="drblank")
    for x in ("src", "dr", "logs"):
        os.makedirs(os.path.join(t, x))
    shutil.copy(TEMPLATE, os.path.join(t, "dr", "day report template.xlsm"))
    with open(os.path.join(t, "t.ini"), "w") as f:
        f.write("""[dayreport]
source_outbox = {t}/src
local_inbox = {t}/inbox
archive_dir = {t}/archive
day_report_dir = {t}/dr
template = {t}/dr/day report template.xlsm
dailysales_dbf =
log_file = {t}/logs/dayreport.log
remove_from_source = yes
{x}
[alerts]
enabled = yes
""".format(t=t, x=extra_ini))
    if state_last:
        d.save_state(os.path.join(t, "logs", "dayreport_state.json"), {"last_data_date": state_last.isoformat()})
    return t


def cfg_of(t):
    cp = configparser.ConfigParser(interpolation=None)
    cp.read(os.path.join(t, "t.ini"))
    return cp["dayreport"]


def put_files(t, day):
    """Copy one real MSM+MCM pair into the POS outbox, re-dated to `day`."""
    for kind in ("MSM", "MCM"):
        src = sorted(x for x in os.listdir(XML) if x.startswith(kind))[-1]
        x = open(os.path.join(XML, src), encoding="iso-8859-1").read()
        for tag in ("EndDate", "BusinessDate", "BeginDate"):
            x = re.sub(r"<%s>[^<]*</%s>" % (tag, tag), "<%s>%s</%s>" % (tag, day.isoformat(), tag), x)
        open(os.path.join(t, "src", "%s_%s.xml" % (kind, day.strftime("%Y%m%d"))), "w",
             encoding="iso-8859-1").write(x)


def run(t, *extra):
    p = subprocess.run([sys.executable, os.path.join(PKG, "dayreport.py"), "--config",
                        os.path.join(t, "t.ini")] + list(extra), env=ENV, capture_output=True, text=True)
    return p.returncode, open(os.path.join(t, "logs", "dayreport.log"), encoding="utf-8").read()


def wb(t, day):
    return os.path.join(t, "dr", "day report %s %d.xlsm" % (d.MONTHS[day.month - 1], day.year))


def cell(path, sheet, ref):
    with zipfile.ZipFile(path) as z:
        return d.read_cell(z, d.sheet_paths(z)[sheet], ref, d.shared_strings(z))


def formula(path, sheet, ref):
    with zipfile.ZipFile(path) as z:
        cells = d._sheet_cells(z, d.sheet_paths(z)[sheet], d.shared_strings(z))
        col, r = d.split_ref(ref)
        return cells.get((r, col))


def vba_bin(path):
    with zipfile.ZipFile(path) as z:
        return z.read("xl/vbaProject.bin")


def state(t):
    return d.load_state(os.path.join(t, "logs", "dayreport_state.json"))


def test_place_blank_unit():
    t = env_dir()
    cfg = cfg_of(t)
    day = dt.date(2026, 11, 26)
    p = wb(t, day)
    assert d.place_blank_day(cfg, day) == "placed"                     # creates the month file too
    assert os.path.exists(p)
    assert cell(p, "Day 26", "A1") == "SALES SUMMARY"                 # Template pasted
    assert cell(p, "Day 26", "Q2") == "112626"                        # date stamp -> A2 "Business date: 112626"
    assert cell(p, "Day 26", "L1") is None                            # not marked filled
    assert d.day_sheet_kind(p, "Day 26") == "blank"
    assert d.day_sheet_kind(p, "Day 25") == "empty"
    assert cell(p, "Day 26", "T2") == "1" and cell(p, "Day 26", "U2") == "NOT USED"   # fallback block
    assert cell(p, "Day 26", "T33") == "32"
    # other sheets untouched byte-for-byte (Summary is updated so closed days drop out of B4:B8)
    with zipfile.ZipFile(TEMPLATE) as a, zipfile.ZipFile(p) as b:
        sa, sb = d.sheet_paths(a), d.sheet_paths(b)
        for n in ("IR_Regular", "Day 25", "Template"):
            assert a.read(sa[n]) == b.read(sb[n]), n
        assert a.read("xl/vbaProject.bin") == b.read("xl/vbaProject.bin")
    assert formula(p, "Summary", "B4") == ("F", d.summary_average_formula("B6"))
    assert d.place_blank_day(cfg, day) == "already"
    # a typed number on an otherwise blank sheet -> never overwritten
    d.place_blank_day(cfg, dt.date(2026, 11, 25))
    tmp = d.write_workbook(p, None, cell_updates={"Day 25": {"B40": 123.45}})
    os.replace(tmp, p)
    before = open(p, "rb").read()
    assert d.day_sheet_kind(p, "Day 25") == "data"
    assert d.place_blank_day(cfg, dt.date(2026, 11, 25)) == "refused"
    assert open(p, "rb").read() == before
    # locked workbook -> DayReportError, file unchanged
    real = os.replace

    def locked(a, b):
        raise PermissionError("locked")
    d.os.replace = locked
    try:
        try:
            d.place_blank_day(cfg, dt.date(2026, 11, 24))
            assert False, "expected DayReportError"
        except d.DayReportError as e:
            assert "locked" in str(e)
    finally:
        d.os.replace = real
    assert d.day_sheet_kind(p, "Day 24") == "empty"
    assert not [x for x in os.listdir(os.path.dirname(p)) if x.startswith("tmp")]
    print("place_blank_unit OK")


def test_candidates():
    t = env_dir()
    cfg = cfg_of(t)
    today = dt.date(2026, 11, 30)
    assert d.missing_dates("2026-11-25", {dt.date(2026, 11, 27)}, today) == \
        [dt.date(2026, 11, 26), dt.date(2026, 11, 28), dt.date(2026, 11, 29)]
    assert d.missing_dates(None, set(), today) == []
    gaps = [dt.date(2026, 11, 26)] + [dt.date(2026, 11, x) for x in (10, 11, 12, 13)]
    assert d.blank_day_candidates(cfg, gaps, today) == [dt.date(2026, 11, 26)]   # 4-day hole skipped
    os.makedirs(os.path.join(t, "archive", "processed", "2026-11-26"))
    assert d.blank_day_candidates(cfg, gaps, today) == []                         # had files once
    assert d.blank_day_candidates(cfg, [dt.date(2026, 9, 30)], today) == []       # older than last month
    assert d.blank_day_candidates(cfg, [dt.date(2026, 10, 1)], today) == [dt.date(2026, 10, 1)]
    print("candidates OK")


def test_run_holiday_between_days():
    """Holiday 2 days ago, files for yesterday: holiday blanked, yesterday filled."""
    hol, yest = TODAY - dt.timedelta(days=2), TODAY - dt.timedelta(days=1)
    t = env_dir(state_last=TODAY - dt.timedelta(days=3))
    put_files(t, yest)
    rc, logtxt = run(t)
    assert rc == 0, logtxt
    assert "Day %d (%s): no Passport files - template day sheet copied" % (hol.day, hol.strftime("%m/%d/%y")) in logtxt, logtxt
    assert cell(wb(t, hol), "Day %d" % hol.day, "Q2") == hol.strftime("%m%d%y")
    assert cell(wb(t, hol), "Day %d" % hol.day, "L1") is None
    assert cell(wb(t, yest), "Day %d" % yest.day, "L1") == "mscode"
    # zero-sales blocks copied from the filled day: same codes/departments, all amounts 0
    hn, yn = "Day %d" % hol.day, "Day %d" % yest.day
    if hol.month == yest.month:
        for ref in ("L2", "L5", "T2", "U2", "U10", "M1", "T1"):
            assert cell(wb(t, hol), hn, ref) == cell(wb(t, yest), yn, ref), ref
        for ref in ("O2", "P2", "O5", "AB2", "AC10"):
            assert float(cell(wb(t, hol), hn, ref)) == 0, ref
        assert d.day_sheet_kind(wb(t, hol), hn) == "blank"
    assert "blank template sheet placed" in logtxt
    assert "no data for" not in logtxt
    assert state(t)["last_data_date"] == yest.isoformat()
    # files for the holiday turn up late -> normal fill replaces the blank sheet
    put_files(t, hol)
    rc, logtxt = run(t)
    assert rc == 0, logtxt
    assert cell(wb(t, hol), "Day %d" % hol.day, "L1") == "mscode"
    print("holiday_between_days OK")


def test_run_trailing_no_files():
    """Thanksgiving case: next morning the POS is reachable but has no files for yesterday."""
    yest = TODAY - dt.timedelta(days=1)
    t = env_dir(state_last=TODAY - dt.timedelta(days=2))
    rc, logtxt = run(t)
    assert rc == 0, logtxt
    assert "template day sheet copied" in logtxt
    assert d.day_sheet_kind(wb(t, yest), "Day %d" % yest.day) == "blank"
    assert "MISSING DAY" in logtxt and "blank template sheet placed" in logtxt
    assert "SUCCESS" in logtxt and "no sales" in logtxt
    assert state(t)["last_data_date"] == yest.isoformat()
    rc, logtxt2 = run(t)                       # next run: nothing more to do, no repeat alert
    assert rc == 0
    new = logtxt2[len(logtxt):]
    assert "template day sheet copied" not in new and "MISSING DAY" not in new, new
    print("trailing_no_files OK")


def test_no_blank_when_pos_down_or_disabled_or_no_fetch():
    yest = TODAY - dt.timedelta(days=1)
    t = env_dir(state_last=TODAY - dt.timedelta(days=2))
    shutil.rmtree(os.path.join(t, "src"))
    rc, logtxt = run(t)
    assert rc == 3 and "template day sheet copied" not in logtxt
    assert not os.path.exists(wb(t, yest))
    t = env_dir(extra_ini="blank_day_from_template = no", state_last=TODAY - dt.timedelta(days=2))
    rc, logtxt = run(t)
    assert "template day sheet copied" not in logtxt and "no Passport files found" in logtxt
    t = env_dir(state_last=TODAY - dt.timedelta(days=2))
    rc, logtxt = run(t, "--no-fetch")
    assert "template day sheet copied" not in logtxt
    t = env_dir(state_last=TODAY - dt.timedelta(days=6))       # 5 missing days -> POS problem, no blanks
    rc, logtxt = run(t)
    assert "template day sheet copied" not in logtxt and "more than blank_day_max_days" in logtxt
    t = env_dir(state_last=TODAY - dt.timedelta(days=2))
    rc, logtxt = run(t, "--dry-run")
    assert "would copy the template day sheet" in logtxt or "would create" in logtxt
    assert not os.path.exists(wb(t, yest))
    print("no_blank_when_pos_down_or_disabled OK")


def test_locked_files_not_called_missing():
    """Workbook locked: the day's files stay in the inbox -> error alert, not 'no Passport files'."""
    yest = TODAY - dt.timedelta(days=1)
    t = env_dir(state_last=TODAY - dt.timedelta(days=2))
    put_files(t, yest)
    real = os.replace

    def locked(a, b):
        if str(b).endswith(".xlsm"):
            raise PermissionError("locked")
        return real(a, b)
    d.os.replace = locked
    try:
        rc = d.main(["--config", os.path.join(t, "t.ini")])
    finally:
        d.os.replace = real
        for h in list(d.log.handlers):
            d.log.removeHandler(h)
            h.close()
    logtxt = open(os.path.join(t, "logs", "dayreport.log"), encoding="utf-8").read()
    assert rc == 1, logtxt
    assert "is locked" in logtxt
    assert "no Passport files found" not in logtxt and "template day sheet copied" not in logtxt, logtxt
    assert "MISSING DAY" not in logtxt, logtxt
    assert os.listdir(os.path.join(t, "inbox"))                    # files kept for the next run
    print("locked_files_not_called_missing OK")


def test_blank_day_command():
    t = env_dir(state_last=dt.date(2026, 11, 25))
    rc, logtxt = run(t, "--blank-day", "2026-11-26")
    assert rc == 0, logtxt
    p = wb(t, dt.date(2026, 11, 26))
    assert d.day_sheet_kind(p, "Day 26") == "blank" and cell(p, "Day 26", "Q2") == "112626"
    assert formula(p, "Summary", "B4") == ("F", d.summary_average_formula("B6"))
    assert formula(p, "Summary", "B12") == ("F", d.summary_average_formula("H131"))
    assert "no sales (--blank-day) - template day sheet copied" in logtxt
    assert state(t)["last_data_date"] == "2026-11-26"
    rc, _ = run(t, "--blank-day", "2026-11-26")              # again -> already there, ok
    assert rc == 0
    # a sheet holding data is refused
    tmp = d.write_workbook(p, None, cell_updates={"Day 20": {"C5": 99}})
    os.replace(tmp, p)
    before = open(p, "rb").read()
    rc, logtxt = run(t, "--blank-day", "2026-11-20,2026-11-21")
    assert rc == 1 and "already holds data" in logtxt
    assert d.day_sheet_kind(p, "Day 21") == "blank"          # the other date still done
    # future date / processed archive refused
    rc, logtxt = run(t, "--blank-day", TODAY.isoformat())
    assert rc == 1 and "only for past days" in logtxt
    os.makedirs(os.path.join(t, "archive", "processed", "2026-11-22"))
    rc, logtxt = run(t, "--blank-day", "2026-11-22")
    assert rc == 1 and "already processed" in logtxt
    rc, _ = run(t, "--blank-day", "11/26/2026")
    assert rc == 2
    print("blank_day_command OK")


def test_summary_average_repair():
    t = env_dir()
    cfg = cfg_of(t)
    p = wb(t, dt.date(2026, 11, 1))
    shutil.copy(TEMPLATE, p)
    assert formula(p, "Summary", "B4")[0] == "F" and formula(p, "Summary", "B4")[1].upper().startswith("AVERAGE")
    upd = d.summary_average_cell_updates(p)
    assert set(upd["Summary"]) == {"B4", "B5", "B6", "B7", "B12", "B16"}

    tmp = d.write_workbook(p, None, cell_updates={"Summary": {"B4": d.Formula("1+1")}})
    os.replace(tmp, p)
    upd = d.summary_average_cell_updates(p)
    assert "B4" not in upd["Summary"] and "B5" in upd["Summary"]   # custom formula left alone

    tmp = d.write_workbook(p, None, cell_updates={"Summary": {"B4": d.Formula("AVERAGE('Day 1:Day 31'!$B$6)")}})
    os.replace(tmp, p)
    before = vba_bin(p)
    assert d.repair_summary_averages(cfg, p) is True
    assert vba_bin(p) == before
    for ref, src in (("B4", "B6"), ("B5", "B7"), ("B6", "B8"), ("B7", "B9"),
                     ("B12", "H131"), ("B16", "H132")):
        assert formula(p, "Summary", ref) == ("F", d.summary_average_formula(src)), ref
    nback = len(os.listdir(os.path.join(t, "dr", "backups")))
    assert d.repair_summary_averages(cfg, p) is False          # idempotent: no second write
    assert len(os.listdir(os.path.join(t, "dr", "backups"))) == nback
    print("summary_average_repair OK")


def test_no_fetch_repairs_existing_workbook():
    """What Mark will do: copy the new dayreport.py and run with the November workbook already there."""
    t = env_dir()
    p = wb(t, dt.date(2026, 11, 1))
    shutil.copy(TEMPLATE, p)
    rc, logtxt = run(t, "--no-fetch")
    assert rc == 0, logtxt
    assert formula(p, "Summary", "B4") == ("F", d.summary_average_formula("B6"))
    assert "Summary averages updated so closed days are left out" in logtxt
    tmpl = os.path.join(t, "dr", "day report template.xlsm")
    assert formula(tmpl, "Summary", "B4") == ("F", d.summary_average_formula("B6"))
    print("no_fetch_repairs_existing_workbook OK")


def _soffice_xlsx(xlsm, outdir):
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    assert exe, "LibreOffice (soffice) is required for the average calculation test"
    os.makedirs(outdir, exist_ok=True)
    r = subprocess.run([exe, "--headless", "--convert-to", "xlsx", "--outdir", outdir, xlsm],
                       capture_output=True, text=True, timeout=180)
    assert r.returncode == 0, r.stderr or r.stdout
    name = os.path.splitext(os.path.basename(xlsm))[0] + ".xlsx"
    return os.path.join(outdir, name)


def test_summary_average_excludes_closed_days():
    """Closed day (L1 blank, gallons 0) is left out of B4; a later fill counts it; empty days ignored."""
    import openpyxl
    t = env_dir()
    cfg = cfg_of(t)
    p = wb(t, dt.date(2026, 11, 1))
    shutil.copy(TEMPLATE, p)
    # Day 1 and Day 2 filled (L1=mscode); Day 3 closed (L1 blank, B6=0); the rest empty.
    tmp = d.write_workbook(p, None, cell_updates={
        "Day 1": {"L1": "mscode", "B6": 100},
        "Day 2": {"L1": "mscode", "B6": 50},
        "Day 3": {"B6": 0},
    })
    os.replace(tmp, p)
    old_xlsx = _soffice_xlsx(p, os.path.join(t, "calc_old"))
    old_b4 = openpyxl.load_workbook(old_xlsx, data_only=True)["Summary"]["B4"].value
    # Old AVERAGE counts the closed day's 0: (100+50+0)/3 = 50
    assert abs(float(old_b4) - 50) < 1e-9, old_b4

    assert d.repair_summary_averages(cfg, p) is True
    new_xlsx = _soffice_xlsx(p, os.path.join(t, "calc_new"))
    new_b4 = openpyxl.load_workbook(new_xlsx, data_only=True)["Summary"]["B4"].value
    # SUM/COUNTA leaves the closed day out: (100+50)/2 = 75
    assert abs(float(new_b4) - 75) < 1e-9, new_b4
    # fuel-order cell D4 = B4*$D$3+200, D3 is 1 in the template
    new_d4 = openpyxl.load_workbook(new_xlsx, data_only=True)["Summary"]["D4"].value
    assert abs(float(new_d4) - 275) < 1e-9, new_d4

    # A later Passport fill writes L1="mscode"; even 0 gallons that day must count.
    tmp = d.write_workbook(p, None, cell_updates={"Day 3": {"L1": "mscode", "B6": 0}})
    os.replace(tmp, p)
    filled_xlsx = _soffice_xlsx(p, os.path.join(t, "calc_filled"))
    filled_b4 = openpyxl.load_workbook(filled_xlsx, data_only=True)["Summary"]["B4"].value
    assert abs(float(filled_b4) - 50) < 1e-9, filled_b4
    print("summary_average_excludes_closed_days OK  (before AVERAGE=%.0f, after SUM/COUNTA=%.0f)"
          % (old_b4, new_b4))


if __name__ == "__main__":
    test_place_blank_unit()
    test_candidates()
    test_run_holiday_between_days()
    test_run_trailing_no_files()
    test_no_blank_when_pos_down_or_disabled_or_no_fetch()
    test_locked_files_not_called_missing()
    test_blank_day_command()
    test_summary_average_repair()
    test_no_fetch_repairs_existing_workbook()
    test_summary_average_excludes_closed_days()
    print("ALL BLANK DAY TESTS PASSED")
