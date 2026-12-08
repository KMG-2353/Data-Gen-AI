"""Engine support for driver/vehicle changes on later transactions and conditional links."""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from app.rulebook.configured import (
    DetailChanges, RulebookError, apply_links, detail_change_plan, load_rulebook,
)

RULEBOOK = Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json"
REINSTATE = ("Issue From Quote", "New Business", "Endorsement", "Cancellation", "Reinstatement")
ADD_BACK = ("Issue From Quote", "New Business", "Endorsement", "Cancellation", "Add From Cancel")
CHANGES = DetailChanges(frozenset({"Endorsement", "Add From Cancel"}), ("add", "edit", "delete"), ())


T, F = True, False
RETRO = ("Issue From Quote", "New Business", "Endorsement", "Endorsement", "Retroactive")


@pytest.mark.parametrize(("path", "scenario", "kinds", "extra", "last"), [
    # Add: the extra driver/vehicle appears on the Endorsement and stays.
    (REINSTATE, 1, (None, None, "add", None, None), (F, F, T, T, T), (T,) * 5),
    # Edit: no extra position at all.
    (REINSTATE, 2, (None, None, "edit", None, None), (F,) * 5, (T,) * 5),
    # Delete (2026-11-30 call): issuance has the requested count; the last requested record keeps
    # its row on the Delete transaction and has none after it. No extra position.
    (REINSTATE, 3, (None, None, "delete", None, None), (F,) * 5, (T, T, T, F, F)),
    # Two changes on the add-back path rotate on: Delete, then Add (the extra record) on Add From Cancel.
    (ADD_BACK, 3, (None, None, "delete", None, "add"), (F, F, F, F, T), (T, T, T, F, F)),
    (ADD_BACK, 1, (None, None, "add", None, "edit"), (F, F, T, T, T), (T,) * 5),
    (ADD_BACK, 2, (None, None, "edit", None, "delete"), (F,) * 5, (T,) * 5),
    # Two endorsements before the Retroactive: Delete, then Add.
    (RETRO, 3, (None, None, "delete", "add", None), (F, F, F, T, T), (T, T, T, F, F)),
])
def test_change_plan_rotates_by_test_case(path, scenario, kinds, extra, last):
    assert detail_change_plan(CHANGES, path, scenario) == (kinds, extra, last)


def test_change_plan_without_an_extra_position_only_edits_an_add():
    assert detail_change_plan(CHANGES, REINSTATE, 1, has_extra=False) == (
        (None, None, "edit", None, None), (F,) * 5, (T,) * 5)


def test_a_single_driver_or_vehicle_is_edited_instead_of_deleted():
    assert detail_change_plan(CHANGES, REINSTATE, 3, count=1) == (
        (None, None, "edit", None, None), (F,) * 5, (T,) * 5)


def test_a_delete_after_an_add_removes_the_added_record():
    add_then_delete = DetailChanges(frozenset({"Endorsement", "Add From Cancel"}), ("add", "delete"), ())
    assert detail_change_plan(add_then_delete, ADD_BACK, 1) == (
        (None, None, "add", None, "delete"), (F, F, T, T, T), (T,) * 5)


def test_an_impossible_add_or_delete_becomes_an_edit():
    twice = DetailChanges(frozenset({"Endorsement", "Add From Cancel"}), ("add",), ())
    assert detail_change_plan(twice, ADD_BACK, 1)[0] == (None, None, "add", None, "edit")


def _variant(tmp_path: Path, change) -> Path:
    data = json.loads(RULEBOOK.read_text())
    change(data)
    target = tmp_path / "mca.json"
    target.write_text(json.dumps(data))
    return target


@pytest.mark.parametrize("change", [
    lambda d: d["structure"]["detail_changes"].update(transactions=["Issue From Quote"]),
    lambda d: d["structure"]["detail_changes"].update(rotation=["replace"]),
    lambda d: d["structure"]["detail_changes"]["sheets"].update(Policy={"action": "policy.agent",
                                                                        "transaction_type": "policy.transaction_type"}),
    lambda d: d["structure"]["detail_changes"]["sheets"]["Vehicle"].update(edit={"vehicle.collision": ["7"]}),
    lambda d: d["links"].append({"id": "bad", "target": "policy.email", "copy": "driver.license_number",
                                 "when": {"ref": "driver.age", "op": "eq", "value": "1"}}),
])
def test_invalid_detail_changes_and_link_conditions_fail_at_load(tmp_path, change):
    with pytest.raises(RulebookError):
        load_rulebook(_variant(tmp_path, change))


def test_conditional_copy_link_blanks_where_its_condition_fails():
    book = load_rulebook(RULEBOOK)
    data = {
        "Policy": {"data": [{"Test Case No": "TS-01-01", "NONOWN-PRTNR": "Yes"},
                            {"Test Case No": "TS-02-01", "NONOWN-PRTNR": "No"}]},
        "Non Owned Vehicle": {"data": [{"Test Case No": "TS-01-01", "# of Employees (If Any)": 4},
                                       {"Test Case No": "TS-02-01", "# of Employees (If Any)": 6}]},
        "NONOWN-PRTNR": {"data": [{"Test Case No": "TS-01-01", "# of Employees (If Any)": "x"},
                                  {"Test Case No": "TS-02-01", "# of Employees (If Any)": "x"}]},
    }
    apply_links(book, data)
    assert [row["# of Employees (If Any)"] for row in data["NONOWN-PRTNR"]["data"]] == [4, ""]
