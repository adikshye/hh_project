import time

from fastapi import FastAPI, HTTPException
from pydantic import BaseModel

app = FastAPI(title="HH.kz Security API")

login_attempts: dict[str, list[float]] = {}


class LoginData(BaseModel):
    email: str
    password: str


class Vacancy(BaseModel):
    title: str
    salary: int


@app.post("/auth/login")
def login(data: LoginData):
    """Authenticate user with rate limiting and SQL injection protection."""
    client_ip = "127.0.0.1"
    now = time.time()
    recent_attempts = [
        ts for ts in login_attempts.get(client_ip, []) if now - ts < 10
    ]
    login_attempts[client_ip] = recent_attempts

    if len(login_attempts[client_ip]) >= 5:
        raise HTTPException(
            status_code=429,
            detail="Too Many Requests. IP уақытша блокталды.",
        )

    login_attempts[client_ip].append(now)

    email_upper = data.email.upper()
    if "OR 1=1" in email_upper or "SELECT" in email_upper:
        raise HTTPException(
            status_code=401,
            detail="SQL Injection қаупі анықталды!",
        )

    if data.email == "AdilShayakhmetov@hh.kz" and data.password == "secret123":
        return {"token": "hh_token_secure"}

    raise HTTPException(status_code=401, detail="Unauthorized")


@app.post("/vacancies")
def create_vacancy(vac: Vacancy):
    """Create a vacancy after checking the title for XSS payloads."""
    title_lower = vac.title.lower()
    if "<script>" in title_lower or "javascript:" in title_lower:
        raise HTTPException(
            status_code=400,
            detail="XSS (Cross-Site Scripting) қаупі анықталды!",
        )

    return {"message": "Created", "data": vac.model_dump()}
