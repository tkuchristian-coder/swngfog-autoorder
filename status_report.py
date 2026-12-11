"""
Query swngfog status for a list of OIDs, output JSON per-OID.
Read-only, no cancel.
"""
import os, sys, json, time
import requests  # 跟 main.py 一樣用 requests(原本的寫法被 swngfog 回 403)

API_KEY = os.environ["SWNGFOG_API_KEY"]
API_URL = "https://www.swngfog.com/api/v1"

def _post(data, timeout):
    resp = requests.post(API_URL, data=data, timeout=timeout)
    resp.raise_for_status()
    return resp.json()

oids_str = os.environ.get("OIDS", "").strip()
if not oids_str:
    print("no OIDs"); sys.exit(0)
oids = [int(x) for x in oids_str.replace(",", " ").split() if x.strip()]
print(f"查 {len(oids)} 個 OID status\n")

results = {}
for i, oid in enumerate(oids):
    try:
        r = {
            "key": API_KEY, "action": "status", "order": str(oid)
        }
        v = _post(r, 20)
        results[oid] = v
    except Exception as e:
        results[oid] = {"error": str(e)}
    if (i+1) % 50 == 0:
        print(f"  進度 {i+1}/{len(oids)}", flush=True)
    time.sleep(0.1)

print("\n=== STATUS_JSON_START ===")
print(json.dumps(results))
print("=== STATUS_JSON_END ===")
