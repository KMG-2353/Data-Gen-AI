"""Shared Auto Policy transaction planning rules."""
import pytest

from app.policies.auto_policy import AutoPolicyProfile, plan_transactions, align_rows


PROFILE = AutoPolicyProfile(
    name="sample-auto",
    transaction_paths=(
        ("New Business", "Endorsement", "Cancellation", "Reinstatement"),
        ("New Business", "Endorsement", "Cancellation", "Add From Cancel"),
    ),
    transaction_sheets=frozenset({"Policy", "Coverage"}),
    scenario_sheets=frozenset({"Application"}),
    detail_sheets=frozenset({"Driver"}),
)


def test_transaction_plan_reuses_configured_paths_across_scenarios():
    plan = plan_transactions(3, PROFILE)
    assert [(item.case_id, item.transaction) for item in plan] == [
        ("TS-01-01", "New Business"), ("TS-01-02", "Endorsement"),
        ("TS-01-03", "Cancellation"), ("TS-01-04", "Reinstatement"),
        ("TS-02-01", "New Business"), ("TS-02-02", "Endorsement"),
        ("TS-02-03", "Cancellation"), ("TS-02-04", "Add From Cancel"),
        ("TS-03-01", "New Business"), ("TS-03-02", "Endorsement"),
        ("TS-03-03", "Cancellation"), ("TS-03-04", "Reinstatement"),
    ]


def test_align_rows_assigns_transaction_and_detail_ids():
    plan = plan_transactions(1, PROFILE)
    rows = [{"Test Case #": "bad", "Transaction Type": "bad", "Full Name": "Name"} for _ in range(8)]
    result = align_rows(rows, plan, "Driver", PROFILE, detail_count=2)
    assert [row["Test Case #"] for row in result] == [
        "TS-01-01-01", "TS-01-01-02", "TS-01-02-01", "TS-01-02-02",
        "TS-01-03-01", "TS-01-03-02", "TS-01-04-01", "TS-01-04-02",
    ]
    assert [row["Transaction Type"] for row in result] == [item.transaction for item in plan for _ in range(2)]
    assert rows[0]["Test Case #"] == "bad"


def test_align_rows_rejects_wrong_count():
    with pytest.raises(ValueError, match="requires 4 rows"):
        align_rows([{"Test Case No": "bad"}], plan_transactions(1, PROFILE), "Policy", PROFILE)


def test_align_scenario_rows_uses_new_business_id():
    result = align_rows([{"Test Case No": "bad"}, {"Test Case No": "bad"}], plan_transactions(2, PROFILE), "Application", PROFILE)
    assert [row["Test Case No"] for row in result] == ["TS-01-01", "TS-02-01"]
