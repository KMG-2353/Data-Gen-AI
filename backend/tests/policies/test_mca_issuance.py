"""MCA issuance transactions (2026-11-13 QA call; relabelled in template rev 7, 2026-11-18).

Every test case starts Issue From Quote -> New Business, then Endorsement,
Cancellation and Reinstatement / Add From Cancel; there is no Gen Quote step.
New Business is a duplicate of Issue From Quote: drivers, vehicles and coverages
are added once, on Issue From Quote, so New Business has no driver/vehicle action,
Driver/Vehicle Change No, Policy Change Yes, and blank coverage tabs.
"""
from __future__ import annotations

import pytest

from tests.policies.test_mca_review_rules import _generate

GEN, ISSUE = "Issue From Quote", "New Business"
# The first four test cases of the path cycle (2026-12-02 call adds the endorsement-only path).
PATHS = {(GEN, ISSUE, "Endorsement", "Cancellation", "Reinstatement"),
         (GEN, ISSUE, "Endorsement", "Cancellation", "Add From Cancel"),
         (GEN, ISSUE, "Endorsement", "Endorsement", "Retroactive"),
         (GEN, ISSUE, "Endorsement", "Endorsement", "Endorsement")}
COVERAGE_TABS = ("Drive Other Car", "Hired Vehicle Coverage", "Non Owned Vehicle", "NONOWN-PRTNR",
                 "Company Information")


@pytest.fixture(scope="module")
def sheets():
    monkeypatch = pytest.MonkeyPatch()
    try:
        yield _generate(monkeypatch, scenarios=4, drivers=2, vehicles=2)
    finally:
        monkeypatch.undo()


def _case(row):
    return next(value for key, value in row.items() if key.startswith("Test Case"))


def _by_step(rows, step):
    return [row for row in rows if _case(row).split("-")[2] == f"{step:02d}"]


def test_every_test_case_starts_issue_from_quote_then_new_business(sheets):
    policy = sheets["Policy"]
    assert len(policy) == 4 * 5
    paths = {tuple(row["Transactions"] for row in policy[i:i + 5]) for i in range(0, len(policy), 5)}
    assert paths == PATHS
    assert [row["Test Case No"] for row in policy[:5]] == [f"TS-01-{step:02d}" for step in range(1, 6)]
    assert "Gen Quote" not in {row["Transactions"] for sheet in sheets.values() for row in sheet
                                  if "Transactions" in row}


def test_change_flags_on_issue_from_quote_and_new_business(sheets):
    for row in _by_step(sheets["Policy"], 1):
        assert (row["Policy Change"], row["Driver Change"], row["Vehicle Change"]) == ("Yes", "Yes", "Yes")
    for row in _by_step(sheets["Policy"], 2):
        assert (row["Policy Change"], row["Driver Change"], row["Vehicle Change"]) == ("Yes", "No", "No")


def test_drivers_and_vehicles_are_added_on_issue_from_quote_only(sheets):
    for sheet in ("Driver", "Vehicle"):
        assert {row["Transaction"] for row in _by_step(sheets[sheet], 1)} == {"Add"}, sheet
        assert {row["Transaction"] for row in _by_step(sheets[sheet], 2)} == {""}, sheet
    for row in _by_step(sheets["Vehicle"], 2):
        assert row["Loss Payee Transaction"] == "", row["Test Case No"]


def test_new_business_repeats_the_issue_from_quote_records(sheets):
    for sheet, fields in {"Driver": ("Full Name", "License Number", "Date of Birth (mmddyyyy)"),
                          "Vehicle": ("VIN", "Type", "Plate #"),
                          "Policy": ("Insured Name", "Street", "Payment Plan", "Insured Contact Name")}.items():
        gen, issue = _by_step(sheets[sheet], 1), _by_step(sheets[sheet], 2)
        assert len(gen) == len(issue)
        for first, second in zip(gen, issue):
            assert [first[f] for f in fields] == [second[f] for f in fields], (sheet, _case(second))


def test_issue_from_quote_and_new_business_are_on_the_effective_date(sheets):
    for gen, issue in zip(_by_step(sheets["Policy"], 1), _by_step(sheets["Policy"], 2)):
        assert gen["Endorsement Date(mmddyyyy)"] == issue["Endorsement Date(mmddyyyy)"] == gen["Effective Date(mmddyyyy)"]


def test_coverage_tabs_are_entered_on_issue_from_quote_only(sheets):
    for tab in COVERAGE_TABS:
        for row in _by_step(sheets[tab], 2):
            assert row["Transaction"] == "", (tab, _case(row))  # no action: blank (2026-11-30 call)
            # Drive Other Car keeps Collision/Comprehensive on every row (existing coverage-tab rule).
            kept = {"Collision", "Comprehensive"} if tab == "Drive Other Car" else set()
            filled = {k: v for k, v in row.items()
                      if v and k not in {"Test Case No", "Transactions", "Transaction"} | kept}
            assert not filled, (tab, filled)
