import requests
from pytest_bdd import given, scenario, then, when


@scenario("lab13_login.feature", "Successful login with correct credentials")
def test_successful_login():
    """BDD scenario for successful login."""


@given("the API is running")
def api_is_running():
    """Precondition assuming the FastAPI server is running."""


@when("I send login request", target_fixture="response")
def send_login_request():
    """Send valid credentials to the login endpoint."""
    return requests.post(
        "http://127.0.0.1:8000/auth/login",
        json={"email": "AdilShayakhmetov@hh.kz", "password": "secret123"},
        timeout=5,
    )


@then("the response status code should be 200")
def check_status_code(response):
    """Assert HTTP 200 OK response."""
    assert response.status_code == 200


@then("the response should contain a token")
def check_token(response):
    """Assert authentication token is present in the JSON payload."""
    assert "token" in response.json()
