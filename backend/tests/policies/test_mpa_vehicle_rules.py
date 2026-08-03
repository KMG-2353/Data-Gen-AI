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


def test_local_vehicle_catalog_has_exactly_the_five_supported_vehicle_identities():
    """Generation must keep VIN, make, model, and year in the approved order."""
    values = {str(number): number for number in range(10)}
    for value, characters in enumerate(("AJ", "BKS", "CLT", "DMU", "ENV", "FW", "GPX", "HY", "RZ"), 1):
        values.update({character: value for character in characters})
    weights = (8, 7, 6, 5, 4, 3, 2, 10, 0, 9, 8, 7, 6, 5, 4, 3, 2)

    vins = [vehicle.vin for vehicle in mpa._VEHICLES]
    assert [
        (vehicle.vin, vehicle.make, vehicle.model, vehicle.model_year)
        for vehicle in mpa._VEHICLES
    ] == [
        ("1FAHP3FN2AW144804", "FORD", "FOCUS", 2010),
        ("5YJ3E1EB9NF256001", "TESLA", "MODEL 3", 2022),
        ("JF2SKAAC6MH498991", "SUBARU", "FORESTER", 2021),
        ("1C4GJXAG2LW143520", "JEEP", "WRANGLER", 2020),
        ("KL4CJHSB2FB263363", "BUICK", "ENCORE", 2015),
    ]
    assert len(set(vins)) == 5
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


def test_new_hampshire_personal_auto_rows_use_ten_verified_addresses():
    rows = [
        {
            "Drivers License State": "NH",
            "House Number": "invalid",
            "Street Address": "invalid",
            "Apartment": "invalid",
            "City": "invalid",
            "State": "NH",
            "Zip": "invalid",
            "VIN Number": "",
            "Model": "",
            "Model Year": "",
        }
        for _ in range(10)
    ]

    result = get_handler("MPA").post_process(
        rows,
        "Sheet1",
        special_instruction="states: NH.",
    )

    assert [
        (
            row["House Number"],
            row["Street Address"],
            row["Apartment"],
            row["City"],
            row["State"],
            row["Zip"],
        )
        for row in result
    ] == [
        ("107", "N Main St", "", "Concord", "NH", "03301"),
        ("229", "Main St", "", "Nashua", "NH", "03060"),
        ("1", "Junkins Ave", "", "Portsmouth", "NH", "03801"),
        ("288", "Central Ave", "", "Dover", "NH", "03820"),
        ("3", "Washington St", "", "Keene", "NH", "03431"),
        ("45", "Beacon St E", "", "Laconia", "NH", "03246"),
        ("51", "N Park St", "", "Lebanon", "NH", "03766"),
        ("31", "Wakefield St", "", "Rochester", "NH", "03867"),
        ("12", "School St", "", "Hanover", "NH", "03755"),
        ("10", "Front St", "", "Exeter", "NH", "03833"),
    ]


def test_nh_policy_state_alone_triggers_verified_address_fields():
    row = {
        "Drivers License State": "",
        "House Number": "1",
        "Street Address": "Junkins Ave",
        "Apartment": "invalid",
        "City": "Concord",
        "State": "NH",
        "Zip": "03301",
        "VIN Number": "",
        "Model": "",
        "Model Year": "",
    }

    result = get_handler("MPA").post_process([row], "Sheet1", "")[0]

    assert (
        result["House Number"],
        result["Street Address"],
        result["City"],
        result["State"],
        result["Zip"],
    ) == ("107", "N Main St", "Concord", "NH", "03301")


def test_massachusetts_personal_auto_rows_use_ten_verified_addresses():
    rows = [
        {
            "Drivers License State": "MA",
            "Drivers License Number": "keep-ma-license",
            "House Number": "invalid",
            "Street Address": "invalid",
            "Apartment": "invalid",
            "City": "invalid",
            "State": "MA",
            "Zip": "invalid",
            "Zip4": "keep-zip4",
            "VIN Number": "",
            "Model": "",
            "Model Year": "",
        }
        for _ in range(10)
    ]

    result = get_handler("MPA").post_process(
        rows,
        "Sheet1",
        special_instruction="states: MA.",
    )

    assert [
        (
            row["House Number"],
            row["Street Address"],
            row["Apartment"],
            row["City"],
            row["State"],
            row["Zip"],
        )
        for row in result
    ] == [
        ("795", "Massachusetts Ave", "", "Cambridge", "MA", "02139"),
        ("93", "Highland Ave", "", "Somerville", "MA", "02143"),
        ("455", "Main St", "", "Worcester", "MA", "01608"),
        ("375", "Merrimack St", "", "Lowell", "MA", "01852"),
        ("36", "Court St", "", "Springfield", "MA", "01103"),
        ("1305", "Hancock St", "", "Quincy", "MA", "02169"),
        ("70", "Allen St", "", "Pittsfield", "MA", "01201"),
        ("4", "Summer St", "", "Haverhill", "MA", "01830"),
        ("59", "Court St", "", "Westfield", "MA", "01085"),
        ("191", "Cabot St", "", "Beverly", "MA", "01915"),
    ]
    assert all(row["Drivers License Number"] == "keep-ma-license" for row in result)
    assert all(row["Zip4"] == "keep-zip4" for row in result)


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


def test_make_company_header_is_linked_to_vin_model_and_year():
    rows = [
        {
            "VIN Number": "wrong",
            "Model": "wrong",
            "Model Year": 1900,
            "Make Company": "wrong",
        }
        for _ in range(5)
    ]

    result = get_handler("MPA").post_process(rows, "Sheet1", special_instruction="")

    assert [
        (
            row["VIN Number"],
            row["Model"],
            row["Model Year"],
            row["Make Company"],
        )
        for row in result
    ] == [
        ("1FAHP3FN2AW144804", "FOCUS", 2010, "FORD"),
        ("5YJ3E1EB9NF256001", "MODEL 3", 2022, "TESLA"),
        ("JF2SKAAC6MH498991", "FORESTER", 2021, "SUBARU"),
        ("1C4GJXAG2LW143520", "WRANGLER", 2020, "JEEP"),
        ("KL4CJHSB2FB263363", "ENCORE", 2015, "BUICK"),
    ]


def test_vehicle_make_header_remains_blank_for_existing_pap_templates():
    rows = [
        {
            "VIN Number": "wrong",
            "Model": "wrong",
            "Model Year": 1900,
            "Vehicle Make": "",
        }
    ]

    result = get_handler("MPA").post_process(rows, "Sheet1", special_instruction="")

    assert result[0]["Vehicle Make"] == ""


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
                "VIN": "1HGCM82633A004352",
                "Make": "HONDA",
                "Model": "Accord",
                "ModelYear": "2003",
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
            assert "1HGCM82633A004352" in url
            assert timeout == 8
            return FakeResponse()

    def unused_fake_urlopen(url, timeout):
        assert "1HGCM82633A004352" in url
        assert timeout == 8
        raise AssertionError("MPA VIN decoding should use the certificate-aware HTTP client")

    monkeypatch.setattr(mpa, "requests", FakeRequests(), raising=False)
    monkeypatch.setattr(mpa, "urlopen", unused_fake_urlopen, raising=False)
    rows = [{"VIN": "", "Make Model": "", "Model Year": ""}]

    result = get_handler("MPA").post_process(
        rows,
        "Sheet1",
        special_instruction="VIN Number: 1HGCM82633A004352",
    )

    assert result == [
        {
            "VIN": "1HGCM82633A004352",
            "Make Model": "HONDA ACCORD",
            "Model Year": 2003,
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


def test_personal_auto_ui_selection_preserves_verified_ma_addresses(monkeypatch):
    session_id = "personal-auto-ma-addresses"
    headers = [
        "Drivers License State",
        "House Number",
        "Street Address",
        "Apartment",
        "City",
        "State",
        "Zip",
        "VIN Number",
        "Model",
        "Model Year",
    ]
    main.sessions[session_id] = {
        "headers_by_sheet": {"Any Sheet": headers},
        "unique_headers_by_sheet": {"Any Sheet": headers},
        "filename": "customer_upload.xlsx",
        "policy_type": "GENERIC",
    }

    def fake_generate_test_data(**kwargs):
        return [
            {
                "Drivers License State": "MA",
                "House Number": "invalid",
                "Street Address": "invalid",
                "Apartment": "invalid",
                "City": "invalid",
                "State": "MA",
                "Zip": "invalid",
                "VIN Number": "",
                "Model": "",
                "Model Year": "",
            }
            for _ in range(3)
        ]

    monkeypatch.setattr(main, "generate_test_data", fake_generate_test_data)

    try:
        asyncio.run(
            main.generate_data(
                {
                    "session_id": session_id,
                    "row_count": 3,
                    "lob_selection": ["Personal Auto Policy"],
                    "state_selection": ["MA"],
                }
            )
        )
        rows = main.sessions[session_id]["generated_data_by_sheet"]["Any Sheet"]["data"]
    finally:
        main.sessions.pop(session_id, None)

    assert [
        (row["City"], row["State"], row["Zip"])
        for row in rows
    ] == [
        ("Cambridge", "MA", "02139"),
        ("Somerville", "MA", "02143"),
        ("Worcester", "MA", "01608"),
    ]


def test_mpa_pipeline_preserves_verified_city_zip_after_handler(monkeypatch):
    session_id = "mpa-address-pipeline"
    headers = [
        "Drivers License State",
        "Drivers License Number",
        "House Number",
        "Street Address",
        "Apartment",
        "City",
        "State",
        "Zip",
        "Zip4",
        "VIN Number",
        "Model",
        "Model Year",
    ]
    main.sessions[session_id] = {
        "headers_by_sheet": {"Sheet1": headers},
        "unique_headers_by_sheet": {"Sheet1": headers},
        "filename": "Auto V1.0.xlsx",
        "policy_type": "MPA",
    }

    def fake_generate_test_data(**kwargs):
        return [
            {
                "Drivers License State": "NH",
                "Drivers License Number": "invalid",
                "House Number": "1",
                "Street Address": "Junkins Ave",
                "Apartment": "",
                "City": "Concord",
                "State": "NH",
                "Zip": "03301",
                "Zip4": "0000",
                "VIN Number": "",
                "Model": "",
                "Model Year": "",
            }
            for _ in range(3)
        ]

    monkeypatch.setattr(main, "generate_test_data", fake_generate_test_data)

    try:
        asyncio.run(
            main.generate_data(
                {
                    "session_id": session_id,
                    "row_count": 3,
                    "state_selection": ["NH"],
                }
            )
        )
        rows = main.sessions[session_id]["generated_data_by_sheet"]["Sheet1"]["data"]
    finally:
        main.sessions.pop(session_id, None)

    assert [
        (row["City"], row["State"], row["Zip"])
        for row in rows
    ] == [
        ("Concord", "NH", "03301"),
        ("Nashua", "NH", "03060"),
        ("Portsmouth", "NH", "03801"),
    ]
