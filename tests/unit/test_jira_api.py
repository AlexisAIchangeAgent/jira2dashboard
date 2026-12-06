"""The rules of the calls to Jira of the Python path (pure): the same as the VBA modules modJira and modHttp."""
import base64
import datetime as dt
import json

import pytest

from jira2dashboard.mockjira import api, jql
from jira2dashboard.mockjira.generator import generate
from jira2dashboard.mockjira.generator import filter_of, project_keys
from jira2dashboard.standalone import jira_api as J


def test_the_jql_is_the_filter_alone_in_parentheses_with_a_fixed_order():
    """AL, 2026-12-06: the Filter of Config is the whole JQL (no sheet Projects); modJira.ExtractionJql writes the same text."""
    assert J.extraction_jql(" project in (ABC, DEF) AND updated >= -90d ") == "(project in (ABC, DEF) AND updated >= -90d) ORDER BY key ASC"
    assert J.extraction_jql("assignee = currentUser() OR reporter = x") == "(assignee = currentUser() OR reporter = x) ORDER BY key ASC"


def test_a_filter_with_its_own_order_is_refused_like_in_the_vba():
    with pytest.raises(J.JiraError) as error:
        J.extraction_jql("status = Done order by key")
    assert error.value.code == 603


def test_the_fake_jira_understands_the_jql():
    dataset = generate(issues=40, projects=project_keys())
    page = api.search(dataset, {"jql": J.extraction_jql(filter_of(project_keys())), "fields": ["key"], "maxResults": 100},
                      tz=120, base_url="http://x", page_clamp=100)
    assert len(page["issues"]) == 40 and page["isLast"] is True
    page = api.search(dataset, {"jql": J.extraction_jql(filter_of(project_keys()[:1])), "fields": ["key"], "maxResults": 100},
                      tz=120, base_url="http://x", page_clamp=100)
    assert {i["key"].split("-")[0] for i in page["issues"]} == {project_keys()[0]}      # only what the Filter names


def test_the_fields_asked_for_are_the_system_ones_then_the_configured_ids():
    fields = {"StoryPointsField": "cf_sp", "BusinessValueField": "", "PIField": "cf_pi", "TeamField": "",
              "SprintField": "cf_sprint", "TargetStartField": "", "TargetEndField": "cf_end"}
    assert J.search_fields("cf_wt", fields) == list(J.ALWAYS_FIELDS) + ["cf_wt", "cf_sp", "cf_pi", "cf_sprint", "cf_end"]
    assert J.search_fields("", {}) == list(J.ALWAYS_FIELDS)


def test_the_search_path_encodes_like_the_vba():
    path = J.search_path('project in ("PRG") ORDER BY key ASC', ["key", "status"], "a+b/c=")
    assert path == ("/rest/api/3/search/jql?jql=project%20in%20%28%22PRG%22%29%20ORDER%20BY%20key%20ASC"
                    "&maxResults=100&fields=key%2Cstatus&nextPageToken=a%2Bb%2Fc%3D")
    assert J.encode("é-._~") == "%C3%A9-._~"


def test_the_changelog_body_and_its_chunks():
    assert json.loads(J.changelog_body(["A-1", "A-2"])) == {"issueIdsOrKeys": ["A-1", "A-2"], "maxResults": 1000}
    assert json.loads(J.changelog_body(["A-1"], "tok"))["nextPageToken"] == "tok"
    assert [len(c) for c in J.chunks([str(n) for n in range(2500)])] == [1000, 1000, 500]


@pytest.mark.parametrize("value, url", [(" https://site.atlassian.net// ", "https://site.atlassian.net"),
                                        ("http://127.0.0.1:8099/", "http://127.0.0.1:8099"),
                                        ("http://jira.invalid", "http://jira.invalid"), ("", "")])
def test_the_base_url_is_https_except_for_the_fake_jira(value, url):
    assert J.check_base_url(value) == url


@pytest.mark.parametrize("value", ["http://site.atlassian.net", "http://localhost.evil.example", "ftp://x"])
def test_a_base_url_in_clear_text_is_refused(value):
    with pytest.raises(J.JiraError, match="BaseUrl must start with https://"):
        J.check_base_url(value)


def test_the_proxy_loses_its_scheme_and_the_account_is_basic():
    assert J.normalize_proxy(" HTTP://proxy.name.com:8080/ ") == "proxy.name.com:8080"
    assert J.normalize_proxy("https://p:1") == "p:1" and J.normalize_proxy("") == ""
    header = J.basic_auth(" me@x.com\t", " tok\r\n")
    assert base64.b64decode(header.removeprefix("Basic ")) == b"me@x.com:tok"


def test_retries_follow_429_and_the_server_errors_only():
    assert [s for s in (200, 400, 401, 404, 407, 429, 500, 503, 599) if J.is_retryable(s)] == [429, 500, 503, 599]


def test_the_wait_grows_and_never_beats_retry_after():
    assert J.retry_delay(0, None, 0.0) == 1.0 and J.retry_delay(0, None, 0.999) == pytest.approx(1.999)
    assert J.retry_delay(3, "", 0.0) == 8.0 and J.retry_delay(10, None, 0.0) == 15.0          # capped at 30 s
    assert J.retry_delay(0, "7", 0.0) == 7.0 and J.retry_delay(0, "500", 0.0) == 120.0
    assert J.retry_delay(0, "Wed, 21 Oct 2026 07:28:00 GMT", 0.0) == 1.0                   # a date: not understood


def test_an_error_names_the_status_the_attempts_what_jira_said_and_a_hint():
    error = J.status_error(401, 1, "", json.dumps({"errorMessages": ["Bad credentials"], "errors": {"jql": "x"}}))
    assert error.code == 602
    assert str(error) == ("HTTP 401 after 1 attempt(s). Bad credentials; jql: x Hint: Jira refused the account (Jira Cloud answers a "
                          "wrong account as an unknown visitor). In the sheet Config_from_user check Email and ApiToken: an API token "
                          "without scopes, made at id.atlassian.com, not expired.")
    assert "Hint: no answer" in str(J.status_error(0, 3, "-2147012867 cannot connect", ""))
    assert str(J.status_error(500, 5, "", "<html>oops</html>")).startswith("HTTP 500 after 5 attempt(s). <html>oops")


def test_an_answer_that_is_not_json_is_named():
    assert J.parse_json(' {"a": 1}', "search") == {"a": 1}
    with pytest.raises(J.JiraError, match="not JSON") as error:
        J.parse_json("<html>login</html>", "search")
    assert error.value.code == 607


# --- the clock of Jira: the Date header of an answer (RFC 1123, always GMT), the AsOf of a run whose Config leaves it empty (modText.ParseHttpDate)
@pytest.mark.parametrize("header, expected", [
    ("Sun, 29 Nov 2026 10:12:03 GMT", dt.datetime(2026, 11, 29, 10, 12, 3)),
    ("Tue, 03 Nov 2026 18:00:00 GMT", dt.datetime(2026, 11, 3, 18, 0)),
    ("  Tue, 3 Nov 2026 18:00:00 GMT ", dt.datetime(2026, 11, 3, 18, 0)),          # one digit, spaces: read
    ("Tue, 03 nov 2026 18:00:00 gmt", dt.datetime(2026, 11, 3, 18, 0)),            # case ignored
    ("Fri, 31 Dec 2099 23:59:59 GMT", dt.datetime(2099, 12, 31, 23, 59, 59)),
])
def test_the_date_header_of_jira_is_read_in_utc(header, expected):
    assert J.parse_http_date(header) == expected


@pytest.mark.parametrize("header", [
    "", None, "yesterday", "Tue, 03 Nov 2026 18:00:00 +0200",     # an offset: not the GMT of HTTP
    "Tue, 31 Feb 2026 18:00:00 GMT", "Tue, 03 Foo 2026 18:00:00 GMT", "Tue, 03 Nov 2026 25:00:00 GMT",
    "Tue, 03 Nov 1999 18:00:00 GMT", "Tue, 03 Nov 2100 18:00:00 GMT",                # 2000 to 2099, as AsOf
    "Tuesday, 03-Nov-26 18:00:00 GMT",                                               # RFC 850: obsolete, not sent by Jira
])
def test_a_date_header_that_cannot_be_read_gives_none(header):
    assert J.parse_http_date(header) is None
