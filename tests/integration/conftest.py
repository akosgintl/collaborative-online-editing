"""Fixtures for live integration tests.

These tests hit a REAL Microsoft 365 tenant and are skipped unless the required
environment is present AND ``COLLAB_RUN_INTEGRATION=1`` is set. Run with:

    COLLAB_RUN_INTEGRATION=1 pytest -m integration
"""

from __future__ import annotations

import os

import pytest

from collab_edit.config import load_settings

REQUIRED = ["COLLAB_TENANT_ID", "COLLAB_CLIENT_ID", "COLLAB_SHAREPOINT_HOST"]


def _enabled() -> bool:
    if os.getenv("COLLAB_RUN_INTEGRATION") != "1":
        return False
    if not (os.getenv("COLLAB_CLIENT_SECRET") or os.getenv("COLLAB_CERTIFICATE_PATH")):
        return False
    return all(os.getenv(k) for k in REQUIRED)


@pytest.fixture(scope="session")
def live_settings():
    if not _enabled():
        pytest.skip(
            "Live integration disabled. Set COLLAB_RUN_INTEGRATION=1 plus tenant env vars "
            "(see .env.example) to enable."
        )
    return load_settings()


@pytest.fixture(scope="session")
def integration_invitee():
    email = os.getenv("COLLAB_TEST_INVITEE")
    if not email:
        pytest.skip("Set COLLAB_TEST_INVITEE to an address you can verify.")
    return email
