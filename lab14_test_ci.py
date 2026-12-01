import pytest
from fastapi.testclient import TestClient

from lab12_api import app, login_attempts

client = TestClient(app)


@pytest.fixture(autouse=True)
def clear_login_attempts():
    """Reset in-memory rate limiting state before each CI test."""
    login_attempts.clear()


def test_ci_login_success():
    """Verify valid login returns 200 and expected token."""
    response = client.post(
        "/auth/login",
        json={"email": "AdilShayakhmetov@hh.kz", "password": "secret123"},
    )
    assert response.status_code == 200
    assert response.json()["token"] == "hh_token_secure"


def test_ci_create_vacancy_success():
    """Verify creating a valid vacancy returns 200 and Created message."""
    response = client.post(
        "/vacancies",
        json={"title": "Senior QA Automation Engineer", "salary": 650000},
    )
    assert response.status_code == 200
    assert response.json()["message"] == "Created"


def test_ci_sql_injection_blocked():
    """Verify SQL injection login attempt returns 401."""
    response = client.post(
        "/auth/login",
        json={"email": "' OR 1=1 --", "password": "password"},
    )
    assert response.status_code == 401


def test_ci_xss_blocked():
    """Verify XSS payload in vacancy title returns 400."""
    response = client.post(
        "/vacancies",
        json={
            "title": "<script>alert('XSS')</script> Developer",
            "salary": 500000,
        },
    )
    assert response.status_code == 400
