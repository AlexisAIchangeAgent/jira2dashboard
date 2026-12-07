"""The calls to Jira with WinHTTP, the network stack of the VBA (modHttp): a proxy that asks for the Windows session
is answered with it (ProxyWindowsAuth), the timeouts and the retries are those of Config.

The answer is read from ResponseBody and decoded as UTF-8 whatever the headers say (ResponseText would turn
"Terminé" into mojibake). Every failed attempt is logged with what Jira said; the wait between two attempts is
injectable, so the tests never sleep.
"""
import logging
import random
import time
from typing import Callable
from urllib.parse import urlsplit

from jira2dashboard.standalone import jira_api as J

PROXY_SETTING_PROXY = 2
AUTOLOGON_ALWAYS, AUTOLOGON_NEVER = 0, 2
RESOLVE_MS = 10_000
log = logging.getLogger("jira2dashboard.extract")


def took(since: float) -> str:
    """" | 1.234 s": the time since `since` (time.monotonic), at the end of an END line of the log."""
    return f" | {time.monotonic() - since:.3f} s"


class WinHttp:
    """One request through the COM object WinHttp.WinHttpRequest.5.1 (synchronous: no Excel to keep alive here). `date` is the Date header of the
    last answer: the clock of Jira, the AsOf of a run whose Config leaves it empty."""
    DATE_HEADER = "Date"

    def __init__(self, timeout_s: int, proxy_server: str, proxy_bypass: str, windows_auth: bool):
        self.timeout_ms = timeout_s * 1000
        self.proxy_server, self.proxy_bypass, self.windows_auth = proxy_server, proxy_bypass, windows_auth
        self.date = ""

    def send(self, method: str, url: str, headers: dict[str, str], body: bytes | None):
        """(status, answer bytes, Retry-After, error). Status 0 = no answer (the error says why)."""
        import pywintypes
        import win32com.client
        try:
            request = win32com.client.Dispatch("WinHttp.WinHttpRequest.5.1")
            request.Open(method, url, False)
            if self.proxy_server:
                request.SetProxy(PROXY_SETTING_PROXY, self.proxy_server, self.proxy_bypass)
            if not self.windows_auth:
                request.SetAutoLogonPolicy(AUTOLOGON_NEVER)
            elif self.proxy_server:
                request.SetAutoLogonPolicy(AUTOLOGON_ALWAYS)
            request.SetTimeouts(RESOLVE_MS, self.timeout_ms, self.timeout_ms, self.timeout_ms)
            for name, value in headers.items():
                request.SetRequestHeader(name, value)
            if body is None:
                request.Send()
            else:
                request.Send(body)
            status = int(request.Status)
            raw = request.ResponseBody
            data = bytes(raw) if raw is not None else b""
            try:
                retry_after = str(request.GetResponseHeader("Retry-After"))
            except pywintypes.com_error:
                retry_after = ""
            try:
                self.date = str(request.GetResponseHeader(self.DATE_HEADER))
            except pywintypes.com_error:
                self.date = ""
            return status, data, retry_after, ""
        except pywintypes.com_error as err:
            info = err.excepinfo or (None,) * 6                 # the WinHTTP error is inside DISP_E_EXCEPTION
            code = info[5] or err.hresult
            detail = info[2] or err.strerror
            return 0, b"", "", f"{code & 0xFFFFFFFF:#010x} {str(detail or '').strip()}"


class JiraClient:
    """Search and changelogs of Jira with the retries of the VBA (429 and 5xx; three network failures stop)."""

    def __init__(self, base_url: str, authorization: str, max_retries: int, transport,
                 sleep: Callable[[float], None] = time.sleep, rnd: Callable[[], float] = random.random):
        self.base_url, self.max_retries, self.transport = base_url, max_retries, transport
        self.headers = {"Accept": "application/json", "Accept-Charset": "utf-8", "Authorization": authorization}
        self.sleep, self.rnd = sleep, rnd
        self.retries = 0                                        # attempts that were not the last: for the Run sheet

    def call(self, method: str, path: str, what: str, body: bytes | None = None):
        headers = dict(self.headers)
        if body is not None:
            headers["Content-Type"] = "application/json; charset=utf-8"
        network_failures, attempts = 0, 0
        status, text, error = 0, "", ""
        for attempt in range(self.max_retries + 1):
            attempts += 1
            status, data, retry_after, error = self.transport.send(method, self.base_url + path, headers, body)
            text = data.decode("utf-8", errors="replace")
            if status == 200:
                break
            said = error if status == 0 else J.jira_message(text)
            last = attempt == self.max_retries
            if status == 0:
                network_failures += 1
                last = last or network_failures >= J.MAX_NETWORK_FAILURES
            elif not J.is_retryable(status):
                last = True
            wait = 0.0 if last else J.retry_delay(attempt, retry_after, self.rnd())
            log.warning("%s: %s %s -> HTTP %s (attempt %d of %d)%s%s. %s", what, method, urlsplit(path).path, status,
                        attempts, self.max_retries + 1, f", Retry-After {retry_after}" if retry_after else "",
                        "" if last else f", retry in {wait:.1f} s", said)
            if last:
                break
            self.retries += 1
            self.sleep(wait)
        if status != 200:
            raise J.status_error(status, attempts, error, text)
        log.debug("%s: %s %s -> HTTP 200 (%d bytes, attempt %d)", what, method, urlsplit(path).path, len(text), attempts)
        return J.parse_json(text, what)

    def require_login(self) -> None:
        """The account first, before any other call (modJira.RequireLogin, AL 2026-11-26): a wrong Email or ApiToken would read empty
        lists, never an error. The account read is never logged (a person)."""
        J.require_account(self.call("GET", "/rest/api/3/myself", "login"))

    def jira_clock(self):
        """The Date header of the last answer (myself, right after require_login) as a naive UTC datetime, None when it cannot be read."""
        return J.parse_http_date(getattr(self.transport, "date", ""))

    def search_all(self, jql: str, fields: list[str]) -> list[dict]:
        """Every issue of the JQL, page after page (nextPageToken until isLast)."""
        issues, token = [], ""
        for page in range(1, J.MAX_SEARCH_PAGES + 1):
            started = time.monotonic()
            answer = self.call("GET", J.search_path(jql, fields, token), "search")
            issues += answer.get("issues") or []
            log.info("END search page %d: %d issues%s", page, len(issues), took(started))
            following = answer.get("nextPageToken") or ""
            if answer.get("isLast") is True or not following:
                return issues
            if following == token:
                raise J.JiraError(606, "Jira keeps sending the same page token: stop here and try again later.")
            token = following
        raise J.JiraError(601, f"Jira search did not end after {J.MAX_SEARCH_PAGES} pages: narrow the extraction "
                               f"with the Filter of the sheet {J.CONFIG}.")

    def jira_fields(self) -> list:
        """Every field of the site (GET field), read once: the field ids that Config lacks (config_from_jira) and the fields that hold a person.
        A call that fails gives none (the fixed list of the Changelog still applies), never an error (modJiraConfig.ReadJiraFields)."""
        if getattr(self, "_fields", None) is None:
            try:
                answer = self.call("GET", "/rest/api/3/field", "fields")
            except J.JiraError as err:
                log.warning("the fields could not be read (%s): only assignee, reporter and creator are hidden in the Changelog", err.code)
                answer = []
            self._fields = answer if isinstance(answer, list) else []
        return self._fields

    def link_types(self) -> list:
        """The issue link types of the site (GET issueLinkType): the one that means blocks. A call that fails gives none (modJiraConfig.ReadLinkTypes)."""
        try:
            answer = self.call("GET", "/rest/api/3/issueLinkType", "link types")
        except J.JiraError as err:
            log.warning("the issue link types could not be read (%s): BlocksLinkType stays as typed", err.code)
            return []
        found = answer.get("issueLinkTypes") if isinstance(answer, dict) else None
        return found if isinstance(found, list) else []

    def user_fields(self) -> frozenset:
        """The ids of the fields that hold a person (schema type or items "user": assignee, reporter, a custom people picker):
        the sheet Changelog keeps no value for them."""
        return frozenset(f["id"] for f in self.jira_fields() if isinstance(f, dict) and f.get("id")
                         and ((f.get("schema") or {}).get("type") == "user" or (f.get("schema") or {}).get("items") == "user"))

    def status_catalog(self) -> dict[str, str]:
        """Every status of the instance with its Jira category (GET statuses/search, 200 a page): status name -> TODO, IN_PROGRESS or DONE (or the key
        of a category object). It only improves what the run knows, so a call that fails ends the reading with what was got, never an error.
        It also keeps `status_names`: status id -> its name now (a status renamed in Jira keeps its id: the changelog says its old name)."""
        out: dict[str, str] = {}
        self.status_names = {}
        start = 0
        for _page in range(100):
            try:
                answer = self.call("GET", f"/rest/api/3/statuses/search?startAt={start}&maxResults=200", "statuses")
            except J.JiraError as err:
                log.warning("the statuses of the instance could not be read (%s): only the categories of the sheet Workflows_from_user and of the tickets apply", err.code)
                break
            values = answer.get("values") if isinstance(answer, dict) else None
            for status in values or []:
                category = status.get("statusCategory")
                category = category.get("key") if isinstance(category, dict) else category
                if isinstance(status, dict) and status.get("name"):
                    out[status["name"]] = category or ""
                    if status.get("id") not in (None, ""):
                        self.status_names[str(status["id"])] = status["name"]
            if not values or answer.get("isLast"):
                break
            start += len(values)
        return out

    def changelogs(self, keys: list[str]) -> list[dict]:
        """The changelog pages of the issues, 1000 keys a call."""
        pages = []
        for number, chunk in enumerate(J.chunks(keys)):
            token, seen, started = "", 0, time.monotonic()
            while True:
                answer = self.call("POST", "/rest/api/3/changelog/bulkfetch", "changelogs",
                                   J.changelog_body(chunk, token))
                pages.append(answer)
                seen += 1
                following = answer.get("nextPageToken") or ""
                if not following:
                    break
                if following == token or seen > J.MAX_CHANGELOG_PAGES:
                    raise J.JiraError(505, "Jira keeps sending the same changelog page: stop here and try again later.")
                token = following
            log.info("END changelogs from issue %d of %d%s", number * J.CHANGELOG_CHUNK + 1, len(keys), took(started))
        return pages
