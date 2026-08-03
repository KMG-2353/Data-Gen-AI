import asyncio
import re

import app.policies.mpa as mpa
from app import main
from app.llm_service import detect_policy_type, detect_policy_type_from_headers
from app.policies import get_handler


MPA_HEADERS = [
    "Ph1 First Name",
    "Ph1 Middle Name",
    "Ph1 Last Name",
    "Ph1 Suffix Name",
    "Ph1 DOB",
    "Ph1 SSN",
    "Ph1 Gender",
    "Ph1 DL State",
    "Ph1 DL Number",
    "Ph1 House Number",
    "Ph1 Street Address",
    "Ph1 Apartment",
    "Ph1 City",
    "Ph1 State",
    "Ph1 Zip",
    "Ph1 Zip4",
    "VIN",
    "Make Model",
    "Model Year",
]


def test_local_vehicle_catalog_has_fifty_unique_checksum_valid_vins():
    """The local catalog is pre-verified with NHTSA; guard its basic integrity."""
    values = {str(number): number for number in range(10)}
    for value, characters in enumerate(("AJ", "BKS", "CLT", "DMU", "ENV", "FW", "GPX", "HY", "RZ"), 1):
        values.update({character: value for character in characters})
    weights = (8, 7, 6, 5, 4, 3, 2, 10, 0, 9, 8, 7, 6, 5, 4, 3, 2)

    vins = [vehicle.vin for vehicle in mpa._VEHICLES]
    assert len(vins) == 50
    assert len(set(vins)) == 50
    for vin in vins:
        remainder = sum(values[character] * weight for character, weight in zip(vin, weights)) % 11
        assert vin[8] == ("X" if remainder == 10 else str(remainder))


def test_mpa_sample_header_routes_to_existing_mpa_backend_path():
    assert detect_policy_type("MPA.xlsx") == "MPA"
    assert detect_policy_type_from_headers({"Sheet1": MPA_HEADERS}) == "MPA"
    assert get_handler("MPA").policy_type == "MPA"


def test_mpa_model_only_header_routes_to_mpa_backend_path():
    headers = [
        "Ph1 State",
        "VIN Number",
        "Model",
        "Model Year",
    ]

    assert detect_policy_type_from_headers({"Sheet1": headers}) == "MPA"


def test_customer_flat_model_headers_route_to_mpa_backend_path():
    headers = [
        "Drivers License State",
        "State",
        "VIN Number",
        "Model",
        "Model Year",
    ]

    assert detect_policy_type_from_headers({"Sheet1": headers}) == "MPA"


def test_selected_state_rows_receive_clean_vin_and_matching_vehicle_details():
    rows = [
        {
            "Ph1 DL State": "CA",
            "Ph1 State": "CA",
            "VIN": "not-a-vin",
            "Make Model": "wrong",
            "Model Year": "1900",
        },
        {
            "Ph1 DL State": "NY",
            "Ph1 State": "NY",
            "VIN": "",
            "Make Model": "",
            "Model Year": "",
        },
    ]

    result = get_handler("MPA").post_process(
        rows,
        "Sheet1",
        special_instruction="states: TX.",
    )

    decoded_triplets = {
        (vehicle.vin, vehicle.make_model, vehicle.model_year)
        for vehicle in mpa._VEHICLES
    }

    assert all(row["Ph1 State"] == "TX" for row in result)
    assert all(row["Ph1 DL State"] == "TX" for row in result)
    assert {
        (row["VIN"], row["Make Model"], row["Model Year"])
        for row in result
    }.issubset(decoded_triplets)


def test_new_hampshire_personal_auto_rows_receive_nh_license_and_zip4_formats():
    rows = [
        {
            "Drivers License State": "NH",
            "Drivers License Number": "invalid",
            "State": "NH",
            "Zip4": "invalid",
            "VIN Number": "",
            "Model": "",
            "Model Year": "",
        }
        for _ in range(6)
    ]

    result = get_handler("MPA").post_process(
        rows,
        "Sheet1",
        special_instruction="states: NH.",
    )

    assert all(re.fullmatch(r"\d{2}[A-Z]{3}\d{5}", row["Drivers License Number"]) for row in result)
    assert all(re.fullmatch(r"\d{4}", str(row["Zip4"])) for row in result)


def test_special_rule_vin_overrides_generated_vehicle_and_sets_its_decoded_fields():
    rows = [
        {
            "Ph1 State": "VA",
            "VIN": "2T1BU40E09C096800",
            "Make Model": "TOYOTA COROLLA",
            "Model Year": 2009,
        }
    ]

    result = get_handler("MPA").post_process(
        rows,
        "Sheet1",
        special_instruction=(
            "states: VA.\n"
            "Special rule: VIN should be 5YJ3E1EB9NF256001."
        ),
    )

    assert result == [
        {
            "Ph1 State": "VA",
            "VIN": "5YJ3E1EB9NF256001",
            "Make Model": "TESLA MODEL 3",
            "Model Year": 2022,
        }
    ]


def test_standalone_model_header_is_rewritten_with_the_vin_and_year():
    rows = [
        {"VIN Number": "2T1BU40E09C096800", "Model": "CR-V", "Model Year": 2009},
        {"VIN Number": "1FAHP3FN2AW144804", "Model": "RAV4", "Model Year": 2010},
        {"VIN Number": "5YJ3E1EB9NF256001", "Model": "Accord", "Model Year": 2022},
        {"VIN Number": "JF2SKAAC6MH498991", "Model": "Explorer", "Model Year": 2021},
        {"VIN Number": "1C4GJXAG2LW143520", "Model": "Camry", "Model Year": 2020},
    ]

    result = get_handler("MPA").post_process(rows, "Sheet1", special_instruction="")

    expected = [mpa._generated_vehicle(index) for index in range(len(rows))]
    assert [row["Model"] for row in result] == [vehicle.model for vehicle in expected]
    assert [row["Model Year"] for row in result] == [
        vehicle.model_year for vehicle in expected
    ]
    assert [row["VIN Number"] for row in result] == [vehicle.vin for vehicle in expected]


def test_flat_customer_rows_receive_matching_and_model_diverse_vehicle_fields():
    rows = [
        {
            "Drivers License State": "NH",
            "State": "NH",
            "VIN Number": "wrong",
            "Model": "wrong",
            "Model Year": 1900,
        }
        for _ in range(5)
    ]

    result = get_handler("MPA").post_process(rows, "Sheet1", special_instruction="")
    triplets = {(vehicle.vin, vehicle.model, vehicle.model_year) for vehicle in mpa._VEHICLES}

    assert all(
        (row["VIN Number"], row["Model"], row["Model Year"]) in triplets
        for row in result
    )
    assert len({row["Model"] for row in result}) == 5


def test_uncatalogued_special_rule_vin_is_cleanly_decoded_through_nhtsa(monkeypatch):
    payload = {
        "Results": [
            {
                "VIN": "KL4CJHSB2FB263363",
                "Make": "BUICK",
                "Model": "Encore",
                "ModelYear": "2015",
                "ErrorCode": "0",
                "ErrorText": "0 - VIN decoded clean",
            }
        ]
    }

    class FakeResponse:
        def raise_for_status(self):
            return None

        def json(self):
            return payload

    class FakeRequests:
        @staticmethod
        def get(url, timeout):
            assert "KL4CJHSB2FB263363" in url
            assert timeout == 8
            return FakeResponse()

    def unused_fake_urlopen(url, timeout):
        assert "KL4CJHSB2FB263363" in url
        assert timeout == 8
        raise AssertionError("MPA VIN decoding should use the certificate-aware HTTP client")

    monkeypatch.setattr(mpa, "requests", FakeRequests(), raising=False)
    monkeypatch.setattr(mpa, "urlopen", unused_fake_urlopen, raising=False)
    rows = [{"VIN": "", "Make Model": "", "Model Year": ""}]

    result = get_handler("MPA").post_process(
        rows,
        "Sheet1",
        special_instruction="VIN Number: KL4CJHSB2FB263363",
    )

    assert result == [
        {
            "VIN": "KL4CJHSB2FB263363",
            "Make Model": "BUICK ENCORE",
            "Model Year": 2015,
        }
    ]


def test_personal_auto_ui_selection_enforces_vehicle_identity_for_any_filename(monkeypatch):
    session_id = "personal-auto-arbitrary-file"
    headers = ["Vehicle (VIN)", "Make/Model", "Model Year"]
    main.sessions[session_id] = {
        "headers_by_sheet": {"Any Sheet": headers},
        "unique_headers_by_sheet": {"Any Sheet": headers},
        "filename": "customer_upload.xlsx",
        "policy_type": "GENERIC",
    }

    def fake_generate_test_data(**kwargs):
        return [
            {
                "Vehicle (VIN)": "invalid",
                "Make/Model": "wrong",
                "Model Year": 1900,
            }
        ]

    monkeypatch.setattr(main, "generate_test_data", fake_generate_test_data)

    try:
        asyncio.run(
            main.generate_data(
                {
                    "session_id": session_id,
                    "row_count": 1,
                    "lob_type": "Monoline",
                    "lob_selection": ["Personal Auto Policy"],
                    "state_selection": ["MA"],
                }
            )
        )
        row = main.sessions[session_id]["generated_data_by_sheet"]["Any Sheet"]["data"][0]
    finally:
        main.sessions.pop(session_id, None)

    expected = mpa._generated_vehicle(0)
    assert row == {
        "Vehicle (VIN)": expected.vin,
        "Make/Model": expected.make_model,
        "Model Year": expected.model_year,
    }
