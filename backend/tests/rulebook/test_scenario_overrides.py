"""Scenario overrides: a plain-English scenario's fixed values, enforced as data.

An override pins one field for one scenario (optionally narrowed to
transactions and detail positions). It is validated against the field contract
up front, beats rules / randomized picks / carry-forward / links for the cells
it pins, and rules that *read* the pinned cell recompute from it.
"""
from pathlib import Path

import pytest

from app.rulebook.configured import RulebookError, apply_rulebook, load_rulebook
from app.rulebook.scenario_overrides import (
    apply_overrides, override_prompt, parse_overrides, verify_overrides,
)

BOOK = load_rulebook(Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json")
PATH = ("Issue From Quote", "New Business", "Endorsement", "Cancellation", "Reinstatement")


def _data(vehicles: int = 2) -> dict:
    policy = [{"Test Case No": f"TS-01-{step:02d}", "Transactions": name, "Agent": "model",
               "Driver Change": "", "Payment Plan": "Direct Bill - 01 Pay", "Monthly Due Day": "15",
               "Account Credit": "model", "Related Policy": "model", "Related policy #": "model"}
              for step, name in enumerate(PATH, 1)]
    driver = [{"Test Case No": f"TS-01-{step:02d}-01", "Transactions": name, "Transaction": ""}
              for step, name in enumerate(PATH, 1)]
    vehicle = [{"Test Case No": f"TS-01-{step:02d}-{detail:02d}", "Transactions": name,
                "Transaction": "", "Type": "Truck", "Use": "Service", "Trailer Use": "", "Size": ""}
               for step, name in enumerate(PATH, 1) for detail in range(1, vehicles + 1)]
    return {"Policy": {"data": policy}, "Driver": {"data": driver}, "Vehicle": {"data": vehicle}}


def test_parse_resolves_ids_and_sheet_headers_and_snaps_dropdown_variants():
    overrides, warnings = parse_overrides(BOOK, [
        {"scenario": 1, "field": "Vehicle!Type", "value": "service/utility trailer", "details": [2]},
        {"scenario": 1, "field": "policy.hired_vehicle_coverage", "value": "No"},
        {"scenario": 1, "field": "driver.license_status", "value": "suspended",
         "transactions": ["endorsement"]},
    ], scenario_count=1)
    assert [o.field for o in overrides] == ["vehicle.type", "policy.hired_vehicle_coverage",
                                            "driver.license_status"]
    assert overrides[0].value == "Service/Utility Trailer" and overrides[0].details == (2,)
    assert overrides[2].value == "Suspended" and overrides[2].transactions == ("Endorsement",)
    assert warnings == []


@pytest.mark.parametrize("item, message", [
    ({"scenario": 1, "field": "policy.payment_plan_typo", "value": "x"}, "unknown field"),
    ({"scenario": 1, "field": "vehicle.type", "value": "Motorcycle"}, "not an allowed option"),
    ({"scenario": 1, "field": "policy.test_case_no", "value": "TS-9"}, "structural"),
    ({"scenario": 1, "field": "policy.transaction_type", "value": "Endorsement"}, "structural"),
    ({"scenario": 1, "field": "policy.agent", "value": "1", "details": [1]}, "detail"),
    ({"scenario": 1, "field": "policy.agent", "value": "1", "transactions": ["Renewal"]}, "transaction"),
    ({"scenario": 3, "field": "policy.agent", "value": "1"}, "scenario"),
    ({"scenario": 1, "field": "policy.agent"}, "value"),
])
def test_parse_rejects_values_the_rulebook_cannot_produce(item, message):
    with pytest.raises(RulebookError, match=message):
        parse_overrides(BOOK, [item], scenario_count=2)


def test_parse_reports_every_error_at_once():
    with pytest.raises(RulebookError) as error:
        parse_overrides(BOOK, [
            {"scenario": 1, "field": "nope", "value": 1},
            {"scenario": 1, "field": "vehicle.type", "value": "Boat"},
        ], scenario_count=1)
    assert "nope" in str(error.value) and "Boat" in str(error.value)


def test_unknown_field_suggests_the_closest_field_ids():
    with pytest.raises(RulebookError, match="vehicle.collision"):
        parse_overrides(BOOK, [{"scenario": 1, "field": "vehicle.colision", "value": "500"}], 1)


def test_overriding_a_rule_owned_field_is_allowed_but_warned():
    _, warnings = parse_overrides(BOOK, [{"scenario": 1, "field": "policy.agent", "value": "00999"}], 1)
    assert len(warnings) == 1 and "fixed_policy_agent" in warnings[0]


def test_pinned_cells_beat_rules_randomized_picks_and_links_while_dependents_recompute():
    overrides, _ = parse_overrides(BOOK, [
        {"scenario": 1, "field": "policy.agent", "value": "00999"},
        {"scenario": 1, "field": "vehicle.type", "value": "Service/Utility Trailer", "details": [2]},
        {"scenario": 1, "field": "driver.transaction", "value": "Add", "transactions": ["Endorsement"]},
    ], scenario_count=1)
    out = apply_rulebook(BOOK, _data(), driver_count=1, vehicle_count=2, seed=7, overrides=overrides)
    assert {row["Agent"] for row in out["Policy"]["data"]} == {"00999"}            # beats literal rule
    second = [row for row in out["Vehicle"]["data"] if row["Test Case No"].endswith("-02")]
    first = [row for row in out["Vehicle"]["data"] if row["Test Case No"].endswith("-01")]
    assert {row["Type"] for row in second} == {"Service/Utility Trailer"}          # beats randomize
    assert {row["Use"] for row in second} == {""}                                   # dependent rule fired
    assert all(row["Trailer Use"] for row in second)
    assert all(row["Type"] != "" for row in first)
    driver = {row["Test Case No"]: row["Transaction"] for row in out["Driver"]["data"]}
    assert driver["TS-01-03-01"] == "Add"                                           # beats no-action rule
    assert driver["TS-01-04-01"] == ""                                              # unscoped rows untouched
    change = {row["Test Case No"]: row["Driver Change"] for row in out["Policy"]["data"]}
    assert change["TS-01-03"] == "Yes" and change["TS-01-04"] == "No"               # link recomputed


def test_rule_reading_a_pinned_dropdown_recomputes():
    # Scenario 1 cycles to Account Credit "No" (no related policy); pinning Yes makes
    # the dependent Related Policy and number rules fire.
    plain = apply_rulebook(BOOK, _data(), driver_count=1, vehicle_count=2)
    assert {(row["Account Credit"], row["Related Policy"], row["Related policy #"])
            for row in plain["Policy"]["data"]} == {("No", "", "")}
    overrides, _ = parse_overrides(BOOK, [
        {"scenario": 1, "field": "policy.account_credit", "value": "yes"},
    ], scenario_count=1)
    out = apply_rulebook(BOOK, _data(), driver_count=1, vehicle_count=2, overrides=overrides)
    assert {(row["Account Credit"], row["Related Policy"], row["Related policy #"])
            for row in out["Policy"]["data"]} == {("Yes", "BO", "100074")}


def test_apply_is_idempotent_and_reports_pinned_cells():
    overrides, _ = parse_overrides(BOOK, [
        {"scenario": 1, "field": "vehicle.type", "value": "Truck", "transactions": ["Issue From Quote"]},
    ], scenario_count=1)
    rows = {sheet: payload["data"] for sheet, payload in _data().items()}
    pinned = apply_overrides(BOOK, rows, overrides)
    assert pinned == {("Vehicle", 0, "Type"), ("Vehicle", 1, "Type")}
    assert apply_overrides(BOOK, rows, overrides) == pinned


def test_verify_reports_pass_mismatch_and_unmatched_scope():
    overrides, _ = parse_overrides(BOOK, [
        {"scenario": 1, "field": "policy.agent", "value": "00999"},
        {"scenario": 1, "field": "vehicle.type", "value": "Truck", "details": [5]},
        {"scenario": 1, "field": "driver.license_status", "value": "Expired"},
    ], scenario_count=1)
    data = _data()
    for row in data["Policy"]["data"]:
        row["Agent"] = "00999"
    for row in data["Driver"]["data"]:
        row["License Status"] = "Active"
    results = {item["field"]: item for item in verify_overrides(BOOK, data, overrides)}
    assert results["policy.agent"]["status"] == "pass" and results["policy.agent"]["cells"] == 5
    assert results["vehicle.type"]["status"] == "no_rows"
    assert results["driver.license_status"]["status"] == "fail"
    assert results["driver.license_status"]["mismatches"][0] == {"case": "TS-01-01-01", "actual": "Active"}


def test_prompt_lists_requirements_per_scenario():
    overrides, _ = parse_overrides(BOOK, [
        {"scenario": 2, "field": "policy.business_description", "value": "Landscaper"},
        {"scenario": 2, "field": "vehicle.type", "value": "Truck", "details": [1],
         "transactions": ["Issue From Quote"]},
    ], scenario_count=2)
    text = override_prompt(BOOK, overrides)
    assert "Scenario 2" in text and 'Policy "Business Description" = "Landscaper"' in text
    assert 'Vehicle "Type" = "Truck" (Issue From Quote; detail 1)' in text


def test_conflicts_name_only_rules_and_links_a_pin_actually_overruled():
    overrides, warnings = parse_overrides(BOOK, [
        {"scenario": 1, "field": "policy.agent", "value": "00999"},
        {"scenario": 1, "field": "policy.cancel_reason", "value": "Vehicle sold", "transactions": ["Cancellation"]},
        {"scenario": 1, "field": "policy.driver_change", "value": "No", "transactions": ["Issue From Quote"]},
    ], scenario_count=1)
    assert [w.split(" = ")[0] for w in warnings] == ["scenario 1: policy.agent"]   # static: unconditional only
    data = _data()
    for row in data["Policy"]["data"]:
        row["Cancel Reason"] = ""
    conflicts: list = []
    apply_rulebook(BOOK, data, driver_count=1, vehicle_count=2, overrides=overrides, conflicts=conflicts)
    found = {(c["owner"], c["case"]): (c["owner_value"], c["pinned_value"]) for c in conflicts}
    assert found[("fixed_policy_agent", "TS-01-01")] == ("00130", "00999")
    assert found[("driver_change_from_driver_actions", "TS-01-01")] == ("Yes", "No")
    assert not any(owner.startswith("policy_cancel_reason") for owner, _ in found)  # scoped pin: no clash
    assert len(conflicts) == len(found)                                               # de-duplicated


def test_unconditional_rule_with_the_same_value_is_not_a_warning():
    _, warnings = parse_overrides(BOOK, [{"scenario": 1, "field": "policy.agent", "value": "00130"}], 1)
    assert warnings == []
