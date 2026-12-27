"""Account only for CVE-2026-137940 when its native binary was physically removed."""
import json
import subprocess
import sys
from datetime import date, datetime, timezone

from app.pillow_runtime import check


def audit() -> None:
    check()
    result = subprocess.run(
        [sys.executable, "-m", "pip_audit", "-r", "requirements.lock", "--format=json"],
        stdout=subprocess.PIPE, text=True, check=False,
    )
    if result.returncode not in (0, 1):
        raise SystemExit(result.returncode)
    packages = json.loads(result.stdout)["dependencies"]
    if not packages or any("skip_reason" in pkg for pkg in packages):
        raise SystemExit("Incomplete dependency scan")
    issues = [(p["name"], p["version"], v["id"], v["fix_versions"])
              for p in packages for v in p["vulns"]]
    if not issues and result.returncode == 0:
        return
    for issue in issues:
        print(issue)
    if (result.returncode != 1 or issues != [("pillow", "13.0.0", "CVE-2026-137940", [])]
            or datetime.now(timezone.utc).date() >= date(2027, 1, 15)):
        raise SystemExit("Unmitigated advisory, available fix, or mitigation expired")
    print("::warning::CVE-2026-137940 remains in upstream Pillow. Native _imagingmath removed. Review by 2027-01-15.")


if __name__ == "__main__":
    audit()
