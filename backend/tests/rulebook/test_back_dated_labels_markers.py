"""Engine options from the 2026-12-09 QA call: back-dated detail rows, per-transaction count
labels and change markers (Add on the first transaction, Edit when a value changed)."""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from app.rulebook.configured import DetailChanges, RulebookError, detail_change_plan, load_rulebook

RULEBOOK = Path(__file__).resolve().parents[2] / "rulebooks" / "mca.json"
T, F = True, False
RETRO = ("Issue From Quote", "New Business", "Endorsement", "Endorsement", "Retroactive")
RETRO_THEN_ENDORSE = ("Issue From Quote", "New Business", "Endorsement", "Endorsement", "Retroactive",
                      "Endorsement")
BACK = DetailChanges(frozenset({"Endorsement", "Add From Cancel"}), ("add", "edit", "delete"), (),
                     (("Retroactive", 2),))


@pytest.mark.parametrize(("path", "scenario", "kinds", "extra", "last"), [
    # Edit, Delete, Retroactive dated as the Edit: the deleted record still exists on that date.
    (RETRO, 2, (None, None, "edit", "delete", None), (F,) * 5, (T,) * 5),
    # Delete, Add, Retroactive dated as the Delete: neither the deleted nor the added record.
    (RETRO, 3, (None, None, "delete", "add", None), (F, F, F, T, F), (T, T, T, F, F)),
    # Edit, Delete, Retroactive (dated as the Edit), then an Add: the endorsement after the
    # Retroactive continues from the Delete, not from the back-dated rows.
    (RETRO_THEN_ENDORSE, 2, (None, None, "edit", "delete", None, "add"), (F, F, F, F, F, T),
     (T, T, T, T, T, F)),
])
def test_a_back_dated_transaction_shows_the_records_of_the_date_it_takes(path, scenario, kinds, extra, last):
    assert detail_change_plan(BACK, path, scenario) == (kinds, extra, last)


def test_without_back_dating_the_retroactive_repeats_its_predecessor():
    plain = DetailChanges(BACK.transactions, BACK.rotation, ())
    assert detail_change_plan(plain, RETRO, 2)[2] == (T, T, T, T, F)


def _variant(tmp_path: Path, change) -> Path:
    data = json.loads(RULEBOOK.read_text())
    change(data)
    target = tmp_path / "mca.json"
    target.write_text(json.dumps(data))
    return target


def _marker(data, **update):
    data["change_markers"][0].update(update)


@pytest.mark.parametrize("change", [
    # back_dated: a known later step, not a change transaction, at least two steps back
    lambda d: d["structure"]["detail_changes"].update(back_dated={"Renewal": 2}),
    lambda d: d["structure"]["detail_changes"].update(back_dated={"Retroactive": 1}),
    lambda d: d["structure"]["detail_changes"].update(back_dated={"Endorsement": 2}),
    lambda d: d["structure"]["detail_changes"].update(back_dated={"Retroactive": "2"}),
    # detail_count_label: detail sheets only, label fields not owned by a rule
    lambda d: d["structure"]["detail_count_label"].update(parts=[["Policy", "Policy"]]),
    lambda d: d["structure"]["detail_count_label"].update(fields=["policy.agent"]),
    lambda d: d["structure"]["detail_count_label"].update(fields=["nope.field"]),
    # change_markers: watched fields on the marker's sheet, options on the field's dropdown, no other owner
    lambda d: _marker(d, watch=["policy.agent"]),
    lambda d: _marker(d, first="Yes"),
    lambda d: _marker(d, changed=""),
    lambda d: _marker(d, field="company_information.transaction"),
    lambda d: _marker(d, field="irpm_worksheet.liability_irpm_adjustment"),
    lambda d: _marker(d, extra=True),
])
def test_invalid_back_dating_labels_and_markers_fail_at_load(tmp_path, change):
    with pytest.raises(RulebookError):
        load_rulebook(_variant(tmp_path, change))


def test_the_active_rulebook_configures_all_three():
    book = load_rulebook(RULEBOOK)
    assert dict(book.detail_changes.back_dated) == {"Retroactive": 2}
    assert book.count_label is not None and [noun for _, noun in book.count_label.parts] == ["Driver", "Vehicle"]
    # v28 (2026-12-10 template): IRPM Transaction became IRPM Adjustment; IRPM Screen holds the same marker.
    assert [(marker.sheet, marker.header, marker.first, marker.changed) for marker in book.change_markers] == [
        ("IRPM Worksheet", "IRPM Adjustment", "Add", "Edit"), ("IRPM Worksheet", "IRPM Screen", "Add", "Edit")]
    assert book.change_markers[0].watch == book.change_markers[1].watch
