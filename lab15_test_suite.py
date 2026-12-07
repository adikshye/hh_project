"""Comprehensive QA test suite (TC-01..TC-20) for hh_project (Lab 15)."""

import time

import pytest
from fastapi.testclient import TestClient

from lab12_api import app, login_attempts
from lab15_core import (
    IPN_RATE,
    MIN_SALARY,
    OPV_RATE,
    calculate_net_salary,
    calculate_qa_metrics,
    filter_vacancies,
    validate_vacancy_payload,
)

client = TestClient(app)


@pytest.fixture(autouse=True)
def clear_login_attempts():
    """Reset in-memory rate-limiter state before each test for isolation."""
    login_attempts.clear()


# --- Unit Tests (TC-01..TC-06) ---


def test_tc01_unit_calculate_net_salary_valid():
    """TC-01: Verify standard gross-to-net salary deduction (OPV 10% + IPN 10%)."""
    assert OPV_RATE == 0.10
    assert IPN_RATE == 0.10
    assert MIN_SALARY == 85000
    assert calculate_net_salary(500000) == 400000.0


def test_tc02_unit_calculate_net_salary_zero_boundary():
    """TC-02: Verify zero boundary salary returns 0.0 without error."""
    assert calculate_net_salary(0) == 0.0


def test_tc03_unit_calculate_net_salary_negative_raises():
    """TC-03: Verify negative gross salary raises ValueError."""
    with pytest.raises(ValueError, match="negative"):
        calculate_net_salary(-10000)


def test_tc04_unit_filter_vacancies_active_and_non_archived():
    """TC-04: Filter active, non-archived vacancies by city and min_salary."""
    vacancies = [
        {
            "title": "QA Automation Engineer",
            "city": "Astana",
            "salary": 650000,
            "status": "active",
            "is_archived": False,
        },
        {
            "title": "Archived QA Lead",
            "city": "Astana",
            "salary": 800000,
            "status": "active",
            "is_archived": True,
        },
        {
            "title": "Closed Backend Dev",
            "city": "Astana",
            "salary": 700000,
            "status": "closed",
            "is_archived": False,
        },
        {
            "title": "Junior QA",
            "city": "Astana",
            "salary": 200000,
            "status": "active",
            "is_archived": False,
        },
        {
            "title": "Almaty SDET",
            "city": "Almaty",
            "salary": 750000,
            "status": "active",
            "is_archived": False,
        },
    ]
    filtered = filter_vacancies(vacancies, city="Astana", min_salary=400000)
    assert len(filtered) == 1
    assert filtered[0]["title"] == "QA Automation Engineer"


def test_tc05_unit_validate_vacancy_payload_valid_and_xss():
    """TC-05: Validate proper payload and reject empty/XSS titles."""
    ok, msg = validate_vacancy_payload("Python Backend Developer", 600000)
    assert ok is True
    assert msg == "OK"

    empty_ok, _ = validate_vacancy_payload("   ", 300000)
    assert empty_ok is False

    xss_ok, _ = validate_vacancy_payload("<script>alert(1)</script> QA", 400000)
    assert xss_ok is False


def test_tc06_unit_validate_vacancy_payload_negative_salary():
    """TC-06: Reject vacancy payload with negative salary."""
    ok, msg = validate_vacancy_payload("QA Engineer", -50000)
    assert ok is False
    assert "negative" in msg.lower()


# --- Integration Tests (TC-07..TC-10) ---


def test_tc07_integration_login_returns_token():
    """TC-07: FastAPI login endpoint returns token on valid credentials."""
    resp = client.post(
        "/auth/login",
        json={"email": "AdilShayakhmetov@hh.kz", "password": "secret123"},
    )
    assert resp.status_code == 200
    assert resp.json() == {"token": "hh_token_secure"}


def test_tc08_integration_core_validation_with_api_create():
    """TC-08: Integrate lab15_core validation with POST /vacancies endpoint."""
    title = "Senior QA Automation Engineer"
    salary = 700000
    is_valid, _ = validate_vacancy_payload(title, salary)
    assert is_valid is True

    resp = client.post("/vacancies", json={"title": title, "salary": salary})
    assert resp.status_code == 200
    body = resp.json()
    assert body["message"] == "Created"
    assert body["data"] == {"title": title, "salary": salary}


def test_tc09_integration_rate_limit_persists_across_requests():
    """TC-09: Verify login_attempts tracks failures and blocks 6th request."""
    for _ in range(5):
        fail_resp = client.post(
            "/auth/login",
            json={"email": "user@hh.kz", "password": "wrong"},
        )
        assert fail_resp.status_code == 401

    assert len(login_attempts.get("127.0.0.1", [])) == 5
    blocked_resp = client.post(
        "/auth/login",
        json={"email": "user@hh.kz", "password": "wrong"},
    )
    assert blocked_resp.status_code == 429


def test_tc10_integration_rate_limit_cleared_between_tests():
    """TC-10: Verify autouse fixture resets rate limiter after TC-09."""
    assert login_attempts == {}
    resp = client.post(
        "/auth/login",
        json={"email": "AdilShayakhmetov@hh.kz", "password": "secret123"},
    )
    assert resp.status_code == 200


# --- System / E2E Tests (TC-11..TC-13) ---


def test_tc11_system_e2e_full_user_workflow():
    """TC-11: E2E flow: login -> publish vacancies -> filter -> net salary."""
    login_resp = client.post(
        "/auth/login",
        json={"email": "AdilShayakhmetov@hh.kz", "password": "secret123"},
    )
    assert login_resp.status_code == 200
    assert "token" in login_resp.json()

    created_records = []
    candidates = [
        {"title": "Middle QA Engineer", "salary": 500000, "city": "Astana"},
        {"title": "Junior QA Intern", "salary": 150000, "city": "Astana"},
    ]
    for item in candidates:
        ok, _ = validate_vacancy_payload(item["title"], item["salary"])
        assert ok is True
        vac_resp = client.post(
            "/vacancies",
            json={"title": item["title"], "salary": item["salary"]},
        )
        assert vac_resp.status_code == 200
        data = vac_resp.json()["data"]
        created_records.append(
            {
                "title": data["title"],
                "salary": data["salary"],
                "city": item["city"],
                "status": "active",
                "is_archived": False,
            }
        )

    matched = filter_vacancies(created_records, city="Astana", min_salary=400000)
    assert len(matched) == 1
    assert calculate_net_salary(matched[0]["salary"]) == 400000.0


def test_tc12_system_invalid_password_rejected():
    """TC-12: Verify system-level rejection with invalid password."""
    resp = client.post(
        "/auth/login",
        json={"email": "AdilShayakhmetov@hh.kz", "password": "wrong_password"},
    )
    assert resp.status_code == 401
    assert resp.json()["detail"] == "Unauthorized"


def test_tc13_system_openapi_and_docs_available():
    """TC-13: Verify Swagger UI (/docs) and OpenAPI schema (/openapi.json)."""
    docs_resp = client.get("/docs")
    schema_resp = client.get("/openapi.json")
    assert docs_resp.status_code == 200
    assert schema_resp.status_code == 200

    schema = schema_resp.json()
    assert schema["info"]["title"] == "HH.kz Security API"
    assert "/auth/login" in schema["paths"]
    assert "/vacancies" in schema["paths"]


# --- API Tests (TC-14..TC-16) ---


def test_tc14_api_status_codes_200_400_401_422():
    """TC-14: Verify API returns expected 200, 400, 401, and 422 codes."""
    r200 = client.post(
        "/vacancies",
        json={"title": "DevOps Engineer", "salary": 600000},
    )
    r400 = client.post(
        "/vacancies",
        json={"title": "javascript:alert(1)", "salary": 600000},
    )
    r401 = client.post(
        "/auth/login",
        json={"email": "unknown@hh.kz", "password": "bad"},
    )
    r422 = client.post(
        "/vacancies",
        json={"title": "QA", "salary": "invalid-int"},
    )
    assert r200.status_code == 200
    assert r400.status_code == 400
    assert r401.status_code == 401
    assert r422.status_code == 422


def test_tc15_api_json_response_schema():
    """TC-15: Verify strict JSON structure of login and vacancy responses."""
    login_data = client.post(
        "/auth/login",
        json={"email": "AdilShayakhmetov@hh.kz", "password": "secret123"},
    ).json()
    assert set(login_data.keys()) == {"token"}
    assert isinstance(login_data["token"], str)

    vac_data = client.post(
        "/vacancies",
        json={"title": "QA Lead", "salary": 900000},
    ).json()
    assert set(vac_data.keys()) == {"message", "data"}
    assert vac_data["message"] == "Created"
    assert set(vac_data["data"].keys()) == {"title", "salary"}
    assert isinstance(vac_data["data"]["title"], str)
    assert isinstance(vac_data["data"]["salary"], int)


def test_tc16_api_response_time_under_500ms():
    """TC-16: Verify API endpoints respond well below 0.5 seconds."""
    t0 = time.perf_counter()
    resp_login = client.post(
        "/auth/login",
        json={"email": "AdilShayakhmetov@hh.kz", "password": "secret123"},
    )
    elapsed_login = time.perf_counter() - t0

    t1 = time.perf_counter()
    resp_vac = client.post(
        "/vacancies",
        json={"title": "Performance Tester", "salary": 550000},
    )
    elapsed_vac = time.perf_counter() - t1

    assert resp_login.status_code == 200
    assert resp_vac.status_code == 200
    assert elapsed_login < 0.5
    assert elapsed_vac < 0.5


# --- UI / Web Interface Checks (TC-17..TC-18) ---


def test_tc17_ui_swagger_dom_elements():
    """TC-17: Verify Swagger UI HTML DOM elements, title, and schema URL."""
    resp = client.get("/docs")
    assert resp.status_code == 200
    html = resp.text
    assert "<title>HH.kz Security API - Swagger UI</title>" in html
    assert 'id="swagger-ui"' in html
    assert "openapi.json" in html


def test_tc18_ui_form_schema_and_validation_feedback():
    """TC-18: Verify Swagger form schema definitions and 422 field feedback."""
    schema = client.get("/openapi.json").json()
    schemas = schema["components"]["schemas"]
    assert set(schemas["LoginData"]["required"]) == {"email", "password"}
    assert set(schemas["Vacancy"]["required"]) == {"title", "salary"}

    bad_form = client.post("/auth/login", json={"email": "only@hh.kz"})
    assert bad_form.status_code == 422
    detail = bad_form.json()["detail"]
    assert detail[0]["loc"] == ["body", "password"]


# --- Security & QA Metrics Tests (TC-19..TC-20) ---


def test_tc19_security_sqli_and_xss_protection():
    """TC-19: Verify SQLi (401) and XSS (400) payloads are blocked."""
    sqli_resp = client.post(
        "/auth/login",
        json={"email": "admin' OR 1=1 --", "password": "x"},
    )
    assert sqli_resp.status_code == 401
    assert "SQL Injection" in sqli_resp.json()["detail"]

    select_resp = client.post(
        "/auth/login",
        json={"email": "SELECT * FROM users", "password": "x"},
    )
    assert select_resp.status_code == 401

    xss_resp = client.post(
        "/vacancies",
        json={"title": "<script>alert('XSS')</script>", "salary": 500000},
    )
    assert xss_resp.status_code == 400
    assert "XSS" in xss_resp.json()["detail"]


def test_tc20_qa_metrics_readiness_decisions():
    """TC-20: Verify calculate_qa_metrics GO, CONDITIONAL GO, NO-GO rules."""
    go = calculate_qa_metrics(passed=28, failed=0, coverage=96.5, critical_bugs=0)
    assert go["total"] == 28
    assert go["pass_rate"] == 100.0
    assert go["fail_rate"] == 0.0
    assert go["release_readiness"] == "GO"

    cond = calculate_qa_metrics(passed=19, failed=1, coverage=85.0, critical_bugs=0)
    assert cond["release_readiness"] == "CONDITIONAL GO"

    nogo_bug = calculate_qa_metrics(passed=20, failed=0, coverage=95.0, critical_bugs=1)
    assert nogo_bug["release_readiness"] == "NO-GO"

    nogo_zero = calculate_qa_metrics(passed=0, failed=0, coverage=0.0, critical_bugs=0)
    assert nogo_zero["release_readiness"] == "NO-GO"
