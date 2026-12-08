"""backend/scripts/mca_scenarios.py — spec planning, grouping and the merged offline run."""
import importlib.util
import sys
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import load_workbook

_SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "mca_scenarios.py"
_spec = importlib.util.spec_from_file_location("mca_scenarios", _SCRIPT)
runner = importlib.util.module_from_spec(_spec)
sys.modules["mca_scenarios"] = runner  # dataclasses resolve annotations via sys.modules
_spec.loader.exec_module(runner)
BOOK = runner._book()


def _spec_with(*scenarios, **defaults):
    return {"defaults": defaults, "scenarios": list(scenarios)}


def test_paths_are_honoured_by_slot_and_any_fills_gaps():
    scenarios = runner.load_spec(BOOK, _spec_with(
        {"name": "a", "path": "Reinstatement"},
        {"name": "b", "path": "Add From Cancel"},
        {"name": "c", "path": "Add From Cancel"},
        {"name": "d"},
    ))
    # path_cycle (2026-12-02 call) gives slots 1-10 Reinstatement, Retroactive, Endorsement,
    # Add From Cancel, 3 endorsements + Retroactive, Endorsement, Reinstatement, Retroactive +
    # Endorsement, Endorsement, Add From Cancel, then repeats; a fixed path takes its next free slot.
    assert [(s.slot, s.path[-1]) for s in scenarios] == [
        (1, "Reinstatement"), (4, "Add From Cancel"), (10, "Add From Cancel"), (2, "Retroactive")]


def test_transaction_scoped_requirement_picks_the_path():
    [scenario] = runner.load_spec(BOOK, _spec_with({"name": "x", "set": [
        {"field": "policy.reinstate_date_mmddyyyy", "value": "", "transactions": ["Reinstatement"]}]}))
    assert scenario.path[-1] == "Reinstatement"


def test_counts_split_groups_and_repeat_expands():
    scenarios = runner.load_spec(BOOK, _spec_with(
        {"name": "two vehicles", "vehicle_count": 2, "repeat": 2},
        {"name": "default"},
        driver_count=1, vehicle_count=1,
    ))
    assert [(s.number, s.group, s.slot) for s in scenarios] == [(1, (1, 2), 1), (2, (1, 2), 2), (3, (1, 1), 1)]
    assert scenarios[1].name == "two vehicles #2"


@pytest.mark.parametrize("scenario, message", [
    ({"name": "x", "path": "Renewal"}, "must identify exactly one transaction path"),
    ({"name": "x", "path": "Add From Cancel",
      "set": [{"field": "policy.reinstate_date_mmddyyyy", "value": "", "transactions": ["Reinstatement"]}]},
     "not all on one transaction path"),
    # Position 2 of one vehicle is the vehicle added or deleted on a later transaction; 3 does not exist.
    ({"name": "x", "vehicle_count": 1, "set": [{"field": "vehicle.type", "value": "Truck", "details": [3]}]},
     "exceed the Vehicle positions 1-2"),
    ({"name": "x", "set": [{"field": "vehicle.type", "value": "Boat"}]}, "not an allowed option"),
    ({"name": "x", "driver_count": 0}, "driver_count must be an integer"),
])
def test_spec_errors_are_reported_before_generation(scenario, message):
    with pytest.raises(runner.SpecError, match=message):
        runner.load_spec(BOOK, _spec_with(scenario))


def test_offline_run_merges_groups_in_spec_order_and_verifies(monkeypatch):
    monkeypatch.setenv("LOCAL_AUTO_DATA_DIR", "")
    scenarios = runner.load_spec(BOOK, _spec_with(
        {"name": "fleet of two", "vehicle_count": 2,
         "set": [{"field": "vehicle.type", "value": "Truck", "details": [2]}]},
        {"name": "flat cancel", "path": "Add From Cancel",
         "set": [{"field": "policy.hired_vehicle_coverage", "value": "No"}]},
        {"name": "suspended", "set": [
            {"field": "driver.license_status", "value": "Suspended", "transactions": ["Endorsement"]}]},
    ))
    content, report = runner.run(BOOK, scenarios, template=None, offline=True)
    workbook = load_workbook(BytesIO(content))
    policy = list(workbook["Policy"].iter_rows(min_row=2, values_only=True))
    assert [row[0] for row in policy][::5] == ["TS-01-01", "TS-02-01", "TS-03-01"]
    assert [row[1] for row in policy[:2]] == ["Issue From Quote", "New Business"]
    assert policy[9][1] == "Add From Cancel"
    # Base vehicles 5 * 2 + 5 + 5, plus the changed vehicle (rulebook detail_changes, by group slot):
    # TS-01 slot 1 adds one on the Endorsement (3 rows), TS-02 slot 4 adds one on the Endorsement
    # then edits on Add From Cancel (3), TS-03 slot 1 adds one on the Endorsement (3).
    assert workbook["Vehicle"].max_row - 1 == 5 * 2 + 5 + 5 + 3 + 3 + 3
    assert all(not s["structure"] for s in report["scenarios"])
    assert [r["status"] for s in report["scenarios"] for r in s["requirements"]] == ["pass"] * 3
    assert report["mode"] == "offline-stub-model"
    markdown = runner.report_markdown(report, Path("out.xlsx"))
    assert "**3/3 pass**" in markdown and "TS-02 — flat cancel" in markdown
    from app import main
    assert main.generate_test_data is not runner._offline_model   # real model restored


def test_local_data_run_copies_private_records_after_generation_and_rejoins(monkeypatch, tmp_path):
    from openpyxl import Workbook

    folder = tmp_path / "MCA"
    folder.mkdir()
    source = Workbook()
    source.active.title = "Policy"
    source["Policy"].append(["Name", "Address", "City", "State", "Zip Code"])
    source["Policy"].append(["PRIVATE INSURED LLC", "1 Private Rd", "MILLIS", "MA", "02054"])
    driver = source.create_sheet("Driver")
    driver.append(["DRVNAM", "FSTNAM", "MIDNAM", "LSTNAM", "DTEBTH", "DRVAGE", "DRVSEX", "LICNUM", "LICSTE", "LICSUS"])
    driver.append(["JANE Q PRIVATE", "JANE", "QUINN", "PRIVATE", "01011990", "36", "Female", "S12345678", "MA", "N"])
    driver.append(["JOHN R SECOND", "JOHN", "ROSS", "SECOND", "02021985", "41", "Male", "S87654321", "MA", "N"])
    vehicle = source.create_sheet("Veh")
    vehicle.append(["VEHID", "MODLYR", "PLATEN", "PLATET", "Make/Model", "Style", "LOCCTY", "LOCZIP", "BODTYP"])
    vehicle.append(["1FTFW1E50MFA00001", "2021", "9TST25", "CON", "FORD F150", "PU", "MILLIS", "02054", "PU"])
    vehicle.append(["1FTFW1E50MFA00002", "2022", "5ABC12", "CON", "FORD F250", "PU", "MILLIS", "02054", "PU"])
    source.save(folder / "MCA LIC, VIN NUM 1.xlsx")

    monkeypatch.setenv("LOCAL_AUTO_DATA_DIR", "")
    scenarios = runner.load_spec(BOOK, _spec_with({"name": "one", "path": "Reinstatement"}))
    content, report = runner.run(BOOK, scenarios, template=None, offline=True, local_root=tmp_path)
    workbook = load_workbook(BytesIO(content))

    def rows(sheet):
        values = list(workbook[sheet].iter_rows(values_only=True))
        return [dict(zip(values[0], row)) for row in values[1:]]

    drivers, vehicles, policy = rows("Driver"), rows("Vehicle"), rows("Policy")
    # Position 2 is the driver/vehicle added on the Endorsement (detail_changes), with its own record.
    assert {(r["Full Name"], r["License Number"]) for r in drivers} == {
        ("JANE Q PRIVATE", "S12345678"), ("JOHN R SECOND", "S87654321")}
    assert {(r["VIN"], r["Plate #"], r["Plate Type"], r["Make/Model"]) for r in vehicles} == {
        ("1FTFW1E50MFA00001", "9TST25", "CON", "FORD F150"), ("1FTFW1E50MFA00002", "5ABC12", "CON", "FORD F250")}
    assert {r["License # / FEIN"] for r in policy} == {"S12345678"}                 # links rerun after merge
    assert {(r["First Name"], r["License Number"]) for r in vehicles} == {
        ("JANE", "S12345678"), ("JOHN", "S87654321")}
    assert report["mode"] == "offline-stub-model + private MCA data"
    assert all(cell.data_type == "s" for row in workbook["Driver"].iter_rows(min_row=2) for cell in row
               if isinstance(cell.value, str))


def test_detail_row_counts_follow_their_count_source_or_one_per_transaction():
    book = runner._book()
    assert runner._count_for(book, "Driver", 3, 2) == 3
    assert runner._count_for(book, "Vehicle", 3, 2) == 2
    assert runner._count_for(book, "Application", 3, 2) == 1         # no count source: one per transaction
