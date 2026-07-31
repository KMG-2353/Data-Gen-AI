import re

from app.policies.generic import enforce_nh_driver_fields


def _row(age: int, state: str = "NH") -> dict[str, str]:
    return {
        "Driver Age": str(age),
        "Drivers License State": state,
        "Drivers License Number": "NH4827391",
        "Years License": "",
    }


def test_nh_driver_fields_use_age_sixteen_and_synthetic_number_format():
    rows = [_row(34), _row(16), _row(15), _row(41)]

    enforce_nh_driver_fields(rows)

    assert [row["Years License"] for row in rows] == ["18", "0", "0", "25"]
    assert all(re.fullmatch(r"\d{2}[A-Z]{3}\d{5}", row["Drivers License Number"]) for row in rows)
    assert all(not row["Drivers License Number"].startswith("NH") for row in rows)
    assert len({row["Drivers License Number"] for row in rows}) == len(rows)


def test_nh_number_normalizer_produces_ten_distinct_values():
    rows = [_row(20 + index) for index in range(10)]

    enforce_nh_driver_fields(rows)

    numbers = [row["Drivers License Number"] for row in rows]
    assert len(numbers) == 10
    assert len(set(numbers)) == 10


def test_non_nh_license_number_is_untouched():
    row = _row(34, state="ME")

    enforce_nh_driver_fields([row])

    assert row["Years License"] == "18"
    assert row["Drivers License Number"] == "NH4827391"
