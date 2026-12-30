# -*- coding: utf-8 -*-
"""Inject the validated channel packet into index.html without private inputs."""
import argparse
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))
AUTOMATION_DIR = os.path.dirname(HERE)
REPO_DIR = os.path.dirname(AUTOMATION_DIR)


def load_json(path):
    with open(path, encoding="utf-8") as handle:
        return json.load(handle)


def replace_assignment(html, name, value):
    marker = "window." + name + "="
    start = html.find(marker)
    if start < 0:
        raise RuntimeError("Missing data assignment: " + name)
    start += len(marker)
    end = html.find(";</script>", start)
    if end < 0:
        raise RuntimeError("Incomplete data assignment: " + name)
    payload = json.dumps(value, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    return html[:start] + payload + html[end:]


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--html", default=os.path.join(REPO_DIR, "index.html"))
    parser.add_argument("--data", default=os.path.join(AUTOMATION_DIR, "data", "channel-data.json"))
    parser.add_argument("--audit", default=os.path.join(AUTOMATION_DIR, "data", "free_update_audit.json"))
    args = parser.parse_args()

    channel = load_json(args.data)
    audit = load_json(args.audit)
    if audit.get("status") != "PASS" or not all((audit.get("checks") or {}).values()):
        raise RuntimeError("Refusing to publish: channel audit did not pass")
    if not (channel.get("channelMeta") or {}).get("dataThrough"):
        raise RuntimeError("Refusing to publish: missing channel dataThrough")
    monthly_dates = ((channel.get("series") or {}).get("graham") or {}).get("dates") or []
    if len(monthly_dates) < 200:
        raise RuntimeError("Refusing to publish: fewer than 200 aligned monthly points")

    with open(args.html, encoding="utf-8") as handle:
        old_html = handle.read()
    new_html = replace_assignment(old_html, "VALUATION_CHANNEL_DATA", channel)
    if new_html == old_html:
        print("No page change; current channel packet is already published.")
        return
    with open(args.html, "w", encoding="utf-8") as handle:
        handle.write(new_html)
    print("Published channel packet through %s into %s" % (channel["channelMeta"]["dataThrough"], args.html))


if __name__ == "__main__":
    main()
