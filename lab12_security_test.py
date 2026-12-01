import requests

BASE_URL = "http://127.0.0.1:8000"


def test_1_sql_injection():
    """Verify SQL injection payload in login email is rejected with 401."""
    response = requests.post(
        f"{BASE_URL}/auth/login",
        json={"email": "' OR 1=1 --", "password": "password"},
        timeout=5,
    )
    assert response.status_code == 401


def test_2_xss_injection():
    """Verify XSS script payload in vacancy title is rejected with 400."""
    response = requests.post(
        f"{BASE_URL}/vacancies",
        json={
            "title": "<script>alert('Hacked')</script> QA Engineer",
            "salary": 500000,
        },
        timeout=5,
    )
    assert response.status_code == 400


def test_3_brute_force():
    """Verify 6 consecutive failed logins trigger 429 rate limiting."""
    response = None
    for _ in range(6):
        response = requests.post(
            f"{BASE_URL}/auth/login",
            json={"email": "admin@hh.kz", "password": "wrong_password"},
            timeout=5,
        )
    assert response is not None
    assert response.status_code == 429
