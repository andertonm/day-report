"""ntfy push alerts against a mock ntfy server. Run: python tests/test_ntfy.py"""
import configparser, datetime as dt, http.server, logging, os, subprocess, sys, tempfile, threading
HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
sys.path.insert(0, PKG)
import dayreport as d

POSTS, STATUS = [], [200]


class Mock(http.server.BaseHTTPRequestHandler):
    def do_POST(self):
        body = self.rfile.read(int(self.headers.get("Content-Length", 0))).decode("utf-8")
        POSTS.append({"path": self.path, "body": body, "title": self.headers.get("Title"),
                      "priority": self.headers.get("Priority"), "tags": self.headers.get("Tags"),
                      "ua": self.headers.get("User-Agent")})
        self.send_response(STATUS[0]); self.end_headers(); self.wfile.write(b"{}")

    def log_message(self, *a):
        pass


srv = http.server.HTTPServer(("127.0.0.1", 0), Mock)
threading.Thread(target=srv.serve_forever, daemon=True).start()
URL = "http://127.0.0.1:%d" % srv.server_port
TOPIC = "dayreport_alerts_test12345"
# no Twilio anywhere: any attempt to use it would be a bug
ENV = dict(os.environ, PYTHON_KEYRING_BACKEND="keyring.backends.null.Keyring",
           TWILIO_ACCOUNT_SID="", TWILIO_AUTH_TOKEN="", TWILIO_FROM="")
logging.basicConfig(level=logging.WARNING)


class Capture(logging.Handler):
    def __init__(self):
        super().__init__(); self.lines = []

    def emit(self, r):
        self.lines.append("%s %s" % (r.levelname, r.getMessage()))


CAP = Capture()
d.log.addHandler(CAP)
d.log.setLevel(logging.INFO)


def cp_of(extra="", alerts="", ntfy=True):
    cp = configparser.ConfigParser(interpolation=None)
    cp.read_string("[dayreport]\nlog_file = x\n[alerts]\nenabled = yes\n%s\n%s%s" % (
        alerts, ("[ntfy]\nserver = %s\ntopic = %s\n" % (URL, TOPIC)) if ntfy else "", extra))
    return cp


def alerter(cp, now=None):
    return d.Alerter(cp, os.path.join(tempfile.mkdtemp(), "state.json"), now or dt.datetime(2026, 12, 2, 5, 30))


def test_send_ntfy_headers_and_body():
    del POSTS[:]
    ok, detail = d.send_ntfy(URL, TOPIC, "Day Report ERROR 12/02", "run failed \u2014 11/29", 4, "dayreport,rotating_light")
    assert ok and detail == "HTTP 200", detail
    p = POSTS[0]
    assert p["path"] == "/" + TOPIC and p["title"] == "Day Report ERROR 12/02"
    assert p["priority"] == "4" and p["tags"] == "dayreport,rotating_light"
    assert p["body"] == "run failed \u2014 11/29" and p["ua"].startswith("dayreport")
    STATUS[0] = 500
    ok, detail = d.send_ntfy(URL, TOPIC, "t", "b")
    assert not ok and "500" in detail
    STATUS[0] = 200
    ok, detail = d.send_ntfy("http://127.0.0.1:1", TOPIC, "t", "b", timeout=2)
    assert not ok and detail                                    # unreachable: no exception
    print("send_ntfy OK")


def test_priority_and_tags_per_type():
    del POSTS[:]
    al = alerter(cp_of())
    for kind in d.ALERT_TYPES:
        al.alert(kind, "text for %s" % kind, key=kind)
    got = {p["title"].replace("Day Report ", "").rsplit(" ", 1)[0].lower().replace(" ", "_"): p for p in POSTS}
    assert set(got) == set(d.ALERT_TYPES), sorted(got)
    for k in ("error", "pos_unreachable", "missed_run", "collision"):
        assert got[k]["priority"] == "4", (k, got[k]["priority"])
    for k in ("success", "missing_day", "already_running"):
        assert got[k]["priority"] == "3", k
    assert got["error"]["title"] == "Day Report ERROR 12/02" and got["error"]["body"] == "text for error"
    assert got["success"]["tags"] == "dayreport,white_check_mark"
    assert got["missing_day"]["tags"] == "dayreport,calendar"
    # urgent_alerts upgrades chosen types to priority 5
    del POSTS[:]
    alerter(cp_of("urgent_alerts = missed_run\n")).alert("missed_run", "x")
    assert POSTS[0]["priority"] == "5"
    print("priority_and_tags OK")


def test_alert_types_filter_and_defaults():
    del POSTS[:]
    al = alerter(cp_of("alerts = error, missed_run\n"))
    al.alert("success", "OK 12/01"); al.alert("missing_day", "x"); al.alert("error", "boom")
    assert [p["title"] for p in POSTS] == ["Day Report ERROR 12/02"]
    del POSTS[:]
    al = alerter(cp_of())                                      # default: every type incl. success
    assert al.ntfy["types"] == set(d.ALERT_TYPES)
    al.alert("success", "OK")
    assert len(POSTS) == 1
    # off switches
    assert alerter(cp_of("enabled = no\n")).ntfy is None
    assert alerter(cp_of(ntfy=False)).ntfy is None
    assert alerter(cp_of("", alerts="")).ntfy is not None
    bad = configparser.ConfigParser(interpolation=None)
    bad.read_string("[ntfy]\ntopic = has space/slash\n")
    assert d.load_ntfy(bad) is None
    print("types_filter OK")


def test_dedup_quiet_hours_and_flush():
    del POSTS[:]
    cp = cp_of(alerts="quiet_hours = 22:00-07:00\nquiet_hours_apply_to = success, missing_day\ndedup_hours = 12\n")
    sp = os.path.join(tempfile.mkdtemp(), "state.json")
    night = dt.datetime(2026, 12, 2, 5, 30)
    al = d.Alerter(cp, sp, night)
    al.alert("success", "OK 12/01 100gal $1000")                # held: quiet hours
    al.alert("error", "boom", key="e1")                         # not a quiet type: sent
    assert [p["title"] for p in POSTS] == ["Day Report ERROR 12/02"]
    assert len(d.load_state(sp)["sms_pending"]) == 1
    al.alert("error", "boom", key="e1")                         # same key within 12h: suppressed
    assert len(POSTS) == 1
    morning = d.Alerter(cp, sp, dt.datetime(2026, 12, 2, 7, 30))
    assert morning.flush_pending() == 1
    assert POSTS[-1]["title"] == "Day Report SUCCESS 12/02" and POSTS[-1]["body"] == "OK 12/01 100gal $1000"
    assert d.load_state(sp)["sms_pending"] == []
    # a failed push is kept for the next flush and never raises
    STATUS[0] = 503
    n = len(POSTS)
    assert morning.alert("collision", "c") == 0
    STATUS[0] = 200
    assert morning.alert("collision", "c") == 1
    print("dedup_quiet_flush OK")


def test_no_twilio_noise_when_only_ntfy():
    del CAP.lines[:]
    al = alerter(cp_of())
    al.alert("error", "boom")
    al.alert("success", "OK")
    bad = [l for l in CAP.lines if "Twilio" in l or "credentials" in l or "SMS" in l]
    assert not bad, bad
    # SMS recipients still work next to ntfy (Twilio optional, not removed)
    cp = cp_of("", alerts="")
    cp.read_string("[recipient.a]\nname = A\nnumber = +15551110001\nalerts = error\n")
    al = alerter(cp)
    sent = []
    orig = d.send_sms
    d.send_sms = lambda to, body: sent.append((to, body)) or True
    try:
        del POSTS[:]
        al.alert("error", "boom")
    finally:
        d.send_sms = orig
    assert sent == [("+15551110001", "Day Report ERROR 12/02: boom")] and len(POSTS) == 1
    print("no_twilio_noise OK")


def test_old_pending_sms_item_still_flushes():
    sp = os.path.join(tempfile.mkdtemp(), "state.json")
    d.save_state(sp, {"sms_pending": [{"dk": "k", "to": "+15551110001", "body": "Day Report X"}]})
    sent = []
    orig = d.send_sms
    d.send_sms = lambda to, body: sent.append(to) or True
    try:
        cp = cp_of(ntfy=False)
        assert d.Alerter(cp, sp, dt.datetime(2026, 12, 2, 12, 0)).flush_pending() == 1
    finally:
        d.send_sms = orig
    assert sent == ["+15551110001"]
    print("old_pending OK")


def run_cli(t, *args):
    p = subprocess.run([sys.executable, os.path.join(PKG, "dayreport.py"), "--config", os.path.join(t, "t.ini")] + list(args),
                       env=ENV, capture_output=True, text=True)
    return p.returncode, p.stdout + p.stderr


def ini_in(extra):
    t = tempfile.mkdtemp()
    open(os.path.join(t, "t.ini"), "w").write(
        "[dayreport]\nday_report_dir = {t}/dr\ntemplate = {t}/x.xlsm\nlocal_inbox = {t}/in\narchive_dir = {t}/a\n"
        "log_file = {t}/logs/dayreport.log\n[alerts]\nenabled = yes\n{x}".format(t=t, x=extra))
    return t


def test_cli_test_ntfy():
    del POSTS[:]
    t = ini_in("[ntfy]\nserver = %s\ntopic = %s\n" % (URL, TOPIC))
    rc, out = run_cli(t, "--test-ntfy")
    assert rc == 0 and "ntfy test sent" in out, out
    assert len(POSTS) == 1 and POSTS[0]["title"] == "Day Report TEST" and "test" in POSTS[0]["body"].lower()
    STATUS[0] = 404
    rc, out = run_cli(t, "--test-ntfy")
    STATUS[0] = 200
    assert rc == 1 and "FAILED" in out and "404" in out, out
    t2 = ini_in("")
    rc, out = run_cli(t2, "--test-ntfy")
    assert rc == 2 and "not set up" in out, out
    # the indented-lines mistake Mark hit with the recipient section: topic is not seen
    t3 = ini_in(" [ntfy]\n topic = %s\n" % TOPIC)
    rc, out = run_cli(t3, "--test-ntfy")
    assert rc == 2, out
    print("cli_test_ntfy OK")


def test_failed_tank_grab_alerts():
    del POSTS[:]
    t = ini_in("[ntfy]\nserver = %s\ntopic = %s\n" % (URL, TOPIC))
    ini = os.path.join(t, "t.ini")
    txt = open(ini).read().replace("log_file", "tank_grab_attempts = 1\ntank_pi_url =\n"
                                   "tank_url = http://127.0.0.1:1/x\nlog_file", 1)
    open(ini, "w").write(txt)
    rc, out = run_cli(t, "--grab-tanks")
    assert rc == 6, out
    assert len(POSTS) == 1 and POSTS[0]["title"].startswith("Day Report ERROR") and "tank readings" in POSTS[0]["body"], POSTS
    assert POSTS[0]["priority"] == "4"
    print("failed_tank_grab_alerts OK")


if __name__ == "__main__":
    test_send_ntfy_headers_and_body()
    test_priority_and_tags_per_type()
    test_alert_types_filter_and_defaults()
    test_dedup_quiet_hours_and_flush()
    test_no_twilio_noise_when_only_ntfy()
    test_old_pending_sms_item_still_flushes()
    test_cli_test_ntfy()
    test_failed_tank_grab_alerts()
    print("ALL NTFY TESTS PASSED")
