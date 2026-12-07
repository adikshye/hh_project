"""HH.kz business logic and QA metrics module for Lab 15."""

OPV_RATE = 0.10
IPN_RATE = 0.10
MIN_SALARY = 85000


def calculate_net_salary(gross: float) -> float:
    """Calculate net salary after OPV (10%) and IPN (10%) deductions."""
    if gross < 0:
        raise ValueError("Gross salary cannot be negative.")
    net_factor = 1.0 - OPV_RATE - IPN_RATE
    return round(gross * net_factor, 2)


def filter_vacancies(
    vacancies: list[dict],
    city: str,
    min_salary: int,
) -> list[dict]:
    """Filter active, non-archived vacancies matching city and min salary."""
    target_city = city.strip().lower()
    results: list[dict] = []
    for vac in vacancies:
        is_active = vac.get("status") == "active"
        not_archived = not bool(vac.get("is_archived", False))
        city_match = str(vac.get("city", "")).strip().lower() == target_city
        salary_ok = int(vac.get("salary", 0)) >= min_salary
        if is_active and not_archived and city_match and salary_ok:
            results.append(vac)
    return results


def validate_vacancy_payload(title: str, salary: int) -> tuple[bool, str]:
    """Validate vacancy title (non-empty, no XSS) and non-negative salary."""
    cleaned = title.strip()
    if not cleaned:
        return False, "Vacancy title must not be empty."

    lowered = cleaned.lower()
    if "<script>" in lowered or "javascript:" in lowered:
        return False, "Potential XSS payload detected in title."

    if salary < 0:
        return False, "Salary must not be negative."

    return True, "OK"


def calculate_qa_metrics(
    passed: int,
    failed: int,
    coverage: float,
    critical_bugs: int,
) -> dict:
    """Compute test execution rates and official release readiness status."""
    total = passed + failed
    if total <= 0:
        return {
            "total": 0,
            "passed": 0,
            "failed": 0,
            "pass_rate": 0.0,
            "fail_rate": 0.0,
            "coverage": round(coverage, 2),
            "critical_bugs": critical_bugs,
            "release_readiness": "NO-GO",
        }

    pass_rate = round((passed / total) * 100.0, 2)
    fail_rate = round((failed / total) * 100.0, 2)

    if critical_bugs > 0 or pass_rate < 90.0 or coverage < 75.0:
        readiness = "NO-GO"
    elif pass_rate == 100.0 and coverage >= 90.0:
        readiness = "GO"
    else:
        readiness = "CONDITIONAL GO"

    return {
        "total": total,
        "passed": passed,
        "failed": failed,
        "pass_rate": pass_rate,
        "fail_rate": fail_rate,
        "coverage": round(coverage, 2),
        "critical_bugs": critical_bugs,
        "release_readiness": readiness,
    }
