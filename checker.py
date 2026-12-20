"""The agent's one tool: look a domain up in blocklist.json.

Set SUBDOMAIN_MATCH=1 to also treat subdomains of a listed domain as listed
(login.paypal-login-verify.xyz is listed because paypal-login-verify.xyz is).
"""
import json
import os
from urllib.parse import urlparse

BLOCKLIST_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "blocklist.json")
SUBDOMAIN_MATCH = os.getenv("SUBDOMAIN_MATCH", "0") == "1"


def normalize_domain(raw) -> str:
    d = str(raw).strip().lower()
    if "//" in d:
        d = urlparse(d).netloc
    d = d.split("/")[0].split("?")[0].removeprefix("www.")
    return d.strip(".,;:!?)\"' ")


def check_domain(domain: str) -> dict:
    with open(BLOCKLIST_PATH) as f:
        blocklist = json.load(f)
    d = normalize_domain(domain)
    hit = d if d in blocklist else None
    if hit is None and SUBDOMAIN_MATCH:
        hit = next((bad for bad in blocklist if d.endswith("." + bad)), None)
    if hit:
        return {"domain": d, "in_blocklist": True, "reason": blocklist[hit]}
    return {"domain": d, "in_blocklist": False, "reason": "Not found in local blocklist"}
