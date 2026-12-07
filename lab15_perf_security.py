"""Performance load test (10/25/50 VUs) and HTTP Security Headers audit."""

import json
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import requests

BASE_URL = "http://127.0.0.1:8000"
OUTPUT_JSON = Path(__file__).resolve().parent / "lab15_audit_results.json"
VU_LEVELS = [10, 25, 50]
REQUESTS_PER_VU = 5
SECURITY_HEADERS = [
    "X-Content-Type-Options",
    "X-Frame-Options",
    "Content-Security-Policy",
]


def _run_virtual_user(requests_count: int) -> list[tuple[float, bool]]:
    """Send sequential POST /vacancies requests using a single keep-alive session."""
    records: list[tuple[float, bool]] = []
    with requests.Session() as session:
        for idx in range(requests_count):
            start = time.perf_counter()
            ok = False
            try:
                resp = session.post(
                    f"{BASE_URL}/vacancies",
                    json={
                        "title": f"QA Load Test Vacancy {idx}",
                        "salary": 550000,
                    },
                    timeout=5,
                )
                ok = resp.status_code == 200
            except requests.RequestException:
                ok = False
            elapsed_ms = (time.perf_counter() - start) * 1000.0
            records.append((elapsed_ms, ok))
    return records


def run_load_level(vus: int, reqs_per_vu: int = REQUESTS_PER_VU) -> dict:
    """Execute concurrent load test for a given number of virtual users."""
    t_start = time.perf_counter()
    latencies: list[float] = []
    error_count = 0

    with ThreadPoolExecutor(max_workers=vus) as executor:
        futures = [executor.submit(_run_virtual_user, reqs_per_vu) for _ in range(vus)]
        for future in futures:
            for elapsed_ms, ok in future.result():
                latencies.append(elapsed_ms)
                if not ok:
                    error_count += 1

    total_time = max(time.perf_counter() - t_start, 1e-6)
    total_requests = len(latencies)
    latencies_sorted = sorted(latencies)
    p95_idx = min(int(0.95 * (total_requests - 1)), total_requests - 1)

    return {
        "vus": vus,
        "requests_per_vu": reqs_per_vu,
        "total_requests": total_requests,
        "success_count": total_requests - error_count,
        "error_count": error_count,
        "error_rate_pct": round((error_count / total_requests) * 100.0, 2),
        "total_duration_s": round(total_time, 4),
        "throughput_rps": round(total_requests / total_time, 2),
        "avg_response_ms": round(sum(latencies) / total_requests, 2),
        "min_response_ms": round(latencies_sorted[0], 2),
        "p95_response_ms": round(latencies_sorted[p95_idx], 2),
        "max_response_ms": round(latencies_sorted[-1], 2),
    }


def audit_security_headers() -> dict:
    """Inspect HTTP response headers and record missing headers as Low defects."""
    resp = requests.get(f"{BASE_URL}/docs", timeout=5)
    lower_headers = {k.lower(): v for k, v in resp.headers.items()}

    checks = []
    residual_defects = []
    for header in SECURITY_HEADERS:
        val = lower_headers.get(header.lower())
        present = val is not None
        checks.append({"header": header, "present": present, "value": val})
        if not present:
            residual_defects.append(
                {
                    "header": header,
                    "severity": "Low",
                    "status": "Open (Residual Defect)",
                    "description": f"Missing HTTP security header: {header}",
                }
            )

    return {
        "endpoint": "/docs",
        "status_code": resp.status_code,
        "headers_checked": checks,
        "missing_count": len(residual_defects),
        "residual_defects": residual_defects,
    }


def main() -> None:
    """Run performance benchmarks and security header audit, saving JSON results."""
    print("=== HH.kz Performance Load Test (POST /vacancies) ===")
    perf_results = []
    for vus in VU_LEVELS:
        metrics = run_load_level(vus)
        perf_results.append(metrics)
        print(
            f"[VUs={metrics['vus']:>2}] "
            f"Reqs={metrics['total_requests']:>3} | "
            f"Avg={metrics['avg_response_ms']:>6.2f} ms | "
            f"P95={metrics['p95_response_ms']:>6.2f} ms | "
            f"Throughput={metrics['throughput_rps']:>7.2f} req/s | "
            f"Errors={metrics['error_rate_pct']:.2f}%"
        )

    print("\n=== HTTP Security Headers Audit (GET /docs) ===")
    headers_audit = audit_security_headers()
    for item in headers_audit["headers_checked"]:
        status = "PRESENT" if item["present"] else "MISSING [Low Severity Residual]"
        print(f" - {item['header']}: {status}")

    payload = {
        "base_url": BASE_URL,
        "performance": perf_results,
        "security_headers_audit": headers_audit,
    }
    OUTPUT_JSON.write_text(
        json.dumps(payload, indent=2, ensure_ascii=False),
        encoding="utf-8",
    )
    print(f"\nSaved audit results to {OUTPUT_JSON.name}")


if __name__ == "__main__":
    main()
