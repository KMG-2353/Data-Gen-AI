"""Regression coverage for PAP address fallback when verification is unavailable."""
from __future__ import annotations

import asyncio

from app import main
from app.rulebook.geo import STATE_GEO


def test_pap_instruction_state_overrides_frontend_and_fills_city_zip(monkeypatch):
    """An explicit state instruction wins over the selected frontend default."""
    session_id = "pap-address-fallback"
    headers = ["Test Case No", "Rating state", "Street", "City", "State", "Zipcode"]
    main.sessions[session_id] = {
        "headers_by_sheet": {"Policy": headers},
        "unique_headers_by_sheet": {"Policy": headers},
        "filename": "PAP.xlsx",
        "policy_type": "PAP",
    }

    monkeypatch.setattr(main, "_configure_openai", lambda: None)
    monkeypatch.setattr(main, "_generate_verified_addresses", lambda *args, **kwargs: {})
    monkeypatch.setattr(
        main,
        "generate_test_data",
        lambda **kwargs: [{
            "Test Case No": "TS-01-01",
            "Rating state": "",
            "Street": "",
            "City": "",
            "State": "",
            "Zipcode": "",
        }],
    )

    try:
        asyncio.run(main.generate_data({
            "session_id": session_id,
            "row_count": 1,
            "state_selection": ["MA"],
            "special_inst": "Only generate data for CA.",
        }))
        row = main.sessions[session_id]["generated_data_by_sheet"]["Policy"]["data"][0]
    finally:
        main.sessions.pop(session_id, None)

    assert row["Rating state"] == row["State"] == "CA"
    assert (row["City"], row["Zipcode"]) in STATE_GEO["CA"]
