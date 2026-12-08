"""Engine capabilities added for the 2026-11-30 MCA call: ``structure.path_cycle`` and field ``list_count``."""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from app.policies.auto_policy import AutoPolicyProfile, plan_transactions
from app.rulebook.configured import (
    RulebookError, _limit_lists, load_rulebook, prompt_constraints, scenario_path_index,
)

RULEBOOK = Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json"


def _variant(tmp_path: Path, change) -> Path:
    data = json.loads(RULEBOOK.read_text())
    change(data)
    target = tmp_path / "mca.json"
    target.write_text(json.dumps(data))
    return target


def test_path_cycle_orders_the_paths_by_test_case_number():
    assert [scenario_path_index(3, (0, 2, 2, 1, 2), n) for n in range(1, 11)] == [0, 2, 2, 1, 2] * 2
    assert [scenario_path_index(2, (), n) for n in range(1, 5)] == [0, 1, 0, 1]  # no cycle: one after another


def test_mca_cancels_in_at_most_half_of_any_request_of_two_or_more():
    book = load_rulebook(RULEBOOK)
    cancelling = {i for i, path in enumerate(book.transaction_paths) if "Cancellation" in path}
    for scenarios in range(2, 21):
        share = sum(scenario_path_index(len(book.transaction_paths), book.path_cycle, n) in cancelling
                    for n in range(1, scenarios + 1)) / scenarios
        assert 0.3 <= share <= 0.5, (scenarios, share)


def test_planner_follows_the_profile_path_cycle():
    profile = AutoPolicyProfile("X", (("A", "B"), ("A", "C")), frozenset({"Policy"}), frozenset({"S"}),
                                frozenset({"Driver"}), path_cycle=(1, 0, 1))
    assert [item.transaction for item in plan_transactions(3, profile) if item.step == 2] == ["C", "B", "C"]
    with pytest.raises(ValueError):
        AutoPolicyProfile("X", (("A", "B"), ("A", "C")), frozenset(), frozenset(), frozenset(), path_cycle=(1,))


@pytest.mark.parametrize("change", [
    lambda d: d["structure"].update(path_cycle=[0, 1]),             # a path is never used
    lambda d: d["structure"].update(path_cycle=[0, 1, 2, 3]),       # no path 3
    lambda d: d["structure"].update(path_cycle="0,1,2"),
    lambda d: next(f for f in d["fields"] if f["id"] == "drive_other_car.listed_drivers")["list_count"].update(
        min=11),                                                    # min above max
    lambda d: next(f for f in d["fields"] if f["id"] == "drive_other_car.listed_drivers")["list_count"].update(
        max_from="policy.agent"),                                   # cap from another sheet
    lambda d: next(f for f in d["fields"] if f["id"] == "drive_other_car.listed_drivers")["list_count"].update(
        separator=" "),
])
def test_invalid_path_cycle_or_list_count_fails_at_load(tmp_path, change):
    with pytest.raises(RulebookError):
        load_rulebook(_variant(tmp_path, change))


def test_list_count_keeps_a_capped_deterministic_number_of_items():
    book = load_rulebook(RULEBOOK)
    fields = {field.id: field for field in book.fields}
    names = "; ".join(f"Person{n} Q Listed{n}" for n in range(10))
    rows = [{"Listed Drivers": names, "# of Individuals": cap} for cap in ("3", "99", "1", "")] + [
        {"Listed Drivers": "Ann B Cole, Dan E Fox", "# of Individuals": "50"}, {"Listed Drivers": "", "# of Individuals": "9"}]
    output = {"Drive Other Car": {"data": rows}}
    _limit_lists(book, output, fields, seed=7, pinned=frozenset())
    kept = [row["Listed Drivers"] for row in rows]
    counts = [len(value.split("; ")) if value else 0 for value in kept]
    assert 2 <= counts[0] <= 3 and 2 <= counts[1] <= 10 and counts[2] == 1 and 2 <= counts[3] <= 10
    assert kept[4] == "Ann B Cole; Dan E Fox" and kept[5] == ""      # commas normalised, blank stays blank
    again = {"Drive Other Car": {"data": [dict(row) for row in rows]}}
    _limit_lists(book, again, fields, seed=7, pinned=frozenset())
    assert [row["Listed Drivers"] for row in again["Drive Other Car"]["data"]] == kept  # idempotent


def test_list_count_is_named_in_the_model_prompt():
    assert '"Listed Drivers": write 10 distinct full names separated by "; "' in prompt_constraints(
        load_rulebook(RULEBOOK), "Drive Other Car")
