"""Characterization tests: pure helpers of testbench/run_vba_tests.py (no Excel needed)."""
import urllib.error
import urllib.request

import pytest

from jira2dashboard.mockjira.server import PAC_PATH, PAC_TYPE, pac_script
from jira2dashboard.testbench import run_vba_tests as rvt


def test_module_sources_reads_and_normalizes(tmp_path, monkeypatch):
    (tmp_path / "modA.bas").write_text('Attribute VB_Name = "modA"\nOption Explicit\n', encoding="ascii")
    monkeypatch.setattr(rvt, "VBA_DIR", tmp_path)
    assert rvt.module_sources(["modA"]) == {"modA": "Option Explicit\r\n"}


def test_module_sources_refuses_non_ascii_source(tmp_path, monkeypatch):
    (tmp_path / "modA.bas").write_bytes("Sub A() ' café\n".encode("utf-8"))
    monkeypatch.setattr(rvt, "VBA_DIR", tmp_path)
    with pytest.raises(UnicodeDecodeError):
        rvt.module_sources(["modA"])


def test_coverage_markers_keeps_order_and_drops_duplicates():
    sources = {"m1": 'Cov "B1"\nCov "A1"\n', "m2": 'x = 1\nCov "B1"\nCov "C1"\n'}
    assert rvt.coverage_markers(sources) == ["B1", "A1", "C1"]


def test_coverage_markers_ignores_other_text():
    assert rvt.coverage_markers({"m": 'Coverage "X"\nCov X\n'}) == []


def test_the_local_server_serves_one_proxy_script_for_t_proxy_script():
    with rvt.pac_server() as url:
        assert url.startswith("http://127.0.0.1:") and url.endswith(PAC_PATH)
        with urllib.request.urlopen(url, timeout=5) as response:
            assert response.headers["Content-Type"] == PAC_TYPE
            assert response.read().decode("ascii") == pac_script(rvt.PAC_PROXY)
        with pytest.raises(urllib.error.HTTPError, match="404"):
            urllib.request.urlopen(url.replace(PAC_PATH, "/other"), timeout=5)
    with pytest.raises(OSError):                                    # closed once the tests are done
        urllib.request.urlopen(url, timeout=2)


def test_real_vba_modules_are_ascii_and_have_unique_markers():
    sources = rvt.module_sources(rvt.ORDER)
    assert len(sources) == 18                                         # - modRovoDebug (Rovo removed, AL 2026-12-06); + modRovoDebug (the button Debug prompt for Rovo, AL 2026-11-26), modPropose (the button Propose values from Jira), modHealth
    markers = rvt.coverage_markers(sources)
    # 65 originally + modParams PRM01..PRM23 + TXT16 (TrimWhite) + JIR14..JIR21 (proxy, Config sheet, hints, filter)
    # + modExtract MEX01..MEX09 (the job: MEX07-09), JIR23 (search page)
    assert len(markers) == 503          # + FLB67-73 (the Cumulative Flow: CfdStatuses, the days up to AsOf, the band headers, AL 2026-12-08) + FLB65-66 (the axis of the Flow Time histogram, AL 2026-12-08) + PRP12-14, MEX34-35 (the PIs of the Features added to the sheet PIs, AL 2026-12-07) + JCF34 (a preview that fails keeps the issue types) + PRM62-63, PRP09-11, MEX32-33 (the sheet IssueTypes: the roles of the types, AL 2026-12-07) - 17 JCF (+ JCF33: the issue types without the workflows), 6 PRP, JIR02 (ProjectsJql moved to modTests) (one button reads Jira: no Read the Jira configuration, no Propose values from Jira; AL 2026-12-07; JCF, PRP renumbered) + MEX29-31 (the Config values from Jira and the Jira workflows written with the raw sheets) - FLB29 (SerialOf: ReadPis reads the PIs), FLB43-48, FLB55, FLB72-73, JCF37-38, PRP15-20 (every metric per PI: no Iterations, no IterationFeatures, no sprints read), + FLB PiProblem/ReadPis, HLT72-73 (no PI read, no PI with dates: AL 2026-12-06; FLB, JCF, PRP renumbered) + MEX28 (RowProjects), JIR03 reused (an empty Filter: 608; ProjectsJql never gets an empty list) - JCF03, HLT04, HLT60-61, PRM20 (no sheet Projects: the missing keys, the tickets not Features, without a team, TeamOfProject; AL 2026-12-06; JCF53, HLT72-74, PRM62 renumbered) - RVD01-11, 28 PRM (the Rovo prompt and CSV: Rovo removed, AL 2026-12-06; PRM renumbered) + RVD07-11 (the button Figures for Rovo: FigureCell, AL 2026-11-29) + TXT44-47, JIR51, PRM79-82, MEX25-27, FLB74 (AsOf empty = the clock of Jira, kept in J2D_AsOfUsed: AL 2026-11-29), PRM83-90, LOG41 (the controls of Config: the arrows of AsOf, the check boxes) - RVD07-15 (the button VBA code for Rovo replaces the debug prompt: RVD01-06, AL 2026-11-27) + HLT74 (an error cell in Workflows takes no other health field down) + FLW25 (a renamed status by its id) + PRM77-78 (one rule per status key, the start statuses of Config: AL 2026-11-27), HLT71-73 (statuses unknown to Jira, fields empty in every ticket) + RVD01-15 (modRovoDebug: the debug prompt for Rovo, AL 2026-11-26) + JIR49-50 (the account checked first: GET myself), JCF51-53 (the project keys Jira did not find, named: AL 2026-11-26) + + FLB70-73 (the headers of Iterations and PIs, a label empty or twice: AL 2026-11-26) + FLB69 (the PIs by Start: DatedPis, AL 2026-11-25) + FLB68, HLT70, PRM75-76 (a PI without dates is left out, not a stop; one PI per row of the CSV: AL 2026-11-25) + MEX24 (the Jira workflows of a status rule: two of one kind) + PRM74 (the prompt for Rovo leaves out what the workbook reads in Jira) + MEX22-23 (RefreshIntervals: Unclassified, a ticket Issues lacks) + MEX20-21 (RefreshRules: the rules made again at 2. Compute the metrics) + FLB67 (the charts need the tables: 3. Draw before 2. Compute) + PRM73, FLB63-66 (the dates of the parameters from 2000 to 2099, whole days, the PIs checked, the modes: audit of 2026-11-23) + HLT68-69 (an AsOf that cannot be read, no ticket read) + HLT63-67 (no start status, no Wait status, a start in the second of the backlog entry, AsOf before the data, VelocityCheck gap) + PRM69-72, JCF50, MEX18-19 (the status rules counted and warned in the log, AL 2026-11-22) + HLT59-61 (the Program tickets that are not Features, a FeatureTypes that matches nothing) + PRP21-28 (the lists of issue types, BlocksLinkType and IsEnd proposed), JCF41-42 (the link types), - PRM10 (LogicalNames: no FieldMapping), PRM56 renumbered PRM10 + FLB49-55 (the data labels of the Velocity chart, the chart and the table Cycle time by status: StatusNames, SelectorColumn) + FLW18-24, FLB43-48 (the PI field history, PIIntervals, IterationFeatures, the chart sheet of the Features) + PRM54-56 (the workbook is locked: Protected View or read-only, error 612) + JIR36-48 (WireWord, WireTypesLines: the JSON type of each field Jira sent) + HLT07-58 (modHealth: the type of the columns written from Jira, TypeProblems) + TXT38-43, JIR28-35 (the date of a changelog found by its value: DateKind, FindDateKey) + TXT36-37 (a date that is a number: the changelog of a real Jira) + FLW17, JCF39-40, MEX15 (the people of the Changelog) + PRP20 (an iteration that makes no sense is not proposed) + FLW14-16, MEX14 (the sheet Changelog) + JCF37-38 (the sprints), PRP15-19 (the iterations) + HLT01-06 (modHealth: what to look at after an extraction) + PRP01-14 (modPropose), JCF35-36 (IsUserProjectAdmin) + TXT31-35 (the real names of the sheets: SheetName, LogicalSheet) + FLW09-13 (status changes whose date cannot be read: left out, counted, their shape logged) + TXT17 (malformed Jira date), PRM24 (AsOf typed as a date), JIR22 (http BaseUrl refused), FLB30-32, FLW08, MEX04-06
    #                                     + code review 2026-11-04: FLB35, HTP08-09, HTP10-11 (Cancel during a retry wait), TXT18-28 (UTF-8 and Base64 in plain VBA), JIR24-25, JSN19-20, PRM25
    #                                     + modLog LOG01..LOG31 (the local log of the runs, its level and run flag, the hint and Notepad after an error, the support codes)
    #                                     + LOG32..LOG37 (the inputs of the run in PARAM lines, the code on RUN end stopped)
    #                                     + LOG38..LOG40 (dates in ISO, the version of the workbook), HTP12 (RETRY line with no answer)
    #                                     - the folder rule of the Rovo CSV (3 PRM markers; PRM53-55 renumbered PRM50-52)
    #                                     + PRM53 (UNKNOWN apart from the empty values), TXT29-30 (the status as rows)
    #                                     + FLB37-40 (the PI axis of the Feature Predictability chart, the table PIMetrics)
    #                                     + FLB41-42 (the PIs of Features that the sheet PIs lacks, in order)
    #                                     + modJiraConfig JCF01..JCF34 (the Jira configuration read into proposal sheets)
    #                                     + PRM26..PRM29 (the column Mandatory of the Config sheet)
    #                                     + modProxy PXY01..PXY11, JIR26-27 (the proxy of the Windows settings)
    #                                     + MEX10..MEX13 (the raw sheets in steps: issue rows, intervals, write, default batch)
    assert sorted(m for m in markers if m.startswith("LOG")) == [f"LOG{n:02d}" for n in range(1, 42)]
    assert sorted(m for m in markers if m.startswith("JCF")) == [f"JCF{n:02d}" for n in range(1, 35)]
    assert sorted(m for m in markers if m.startswith("PRM")) == [f"PRM{n:02d}" for n in range(1, 64)]
    assert sorted(m for m in markers if m.startswith("MEX")) == [f"MEX{n:02d}" for n in range(1, 36)]
    assert sorted(m for m in markers if m.startswith("PXY")) == [f"PXY{n:02d}" for n in range(1, 12)]
    assert sorted(m for m in markers if m.startswith("HLT")) == [f"HLT{n:02d}" for n in range(1, 74)]
    # + modFlowBuild FLB01..FLB55 (build of the flow sheets, the data checks and the charts, the PI axis, the data labels, the cycle time by status)
    assert sorted(m for m in markers if m.startswith("FLB")) == [f"FLB{n:02d}" for n in range(1, 74)]


def test_every_button_macro_exists_in_modbuttons():
    text = rvt.module_sources(["modButtons"])["modButtons"]
    for _cell, _caption, macro in rvt.BUTTONS:
        assert f"Sub {macro.split('.')[1]}" in text
