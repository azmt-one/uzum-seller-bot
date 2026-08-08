from pathlib import Path


path = Path("qa/test_fbo_booking_flow.py")
source = path.read_text(encoding="utf-8")
old = "main.has_paid_subscription"
new = "main.has_active_subscription"
count = source.count(old)
if count == 0:
    print("FBO trial test stubs already updated")
else:
    source = source.replace(old, new)
    path.write_text(source, encoding="utf-8")
    print(f"Updated {count} FBO subscription test stubs")
