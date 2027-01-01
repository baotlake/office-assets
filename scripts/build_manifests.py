#!/usr/bin/env python3
"""Checks manifest.json against the files and writes a copy of it for each site.

A file's CORS header holds one exact origin (no *.ziziyi.com), so every site has
its own copy, named after the first part of its domain: the website asks for
manifest.<that part>.json. Run before every deploy.
"""
import json
import re
import sys

from common import LANGS, ROOT

# To add a site, add it here
ORIGINS = ["https://office.ziziyi.com", "https://o.ziziyi.com", "http://localhost:3000"]

PUBLIC = ROOT / "public"
HEADERS = PUBLIC / "_headers"
START, END = "# Manifests: written by scripts/build_manifests.py\n", "# End of manifests\n"

manifest = json.loads((ROOT / "manifest.json").read_text("utf-8"))
problems = []
listed = set()


def need(path):
    listed.add(path)
    if not (PUBLIC / path).is_file():
        problems.append(f"missing file: {path}")
        return False
    return True


def read_site():
    """The website's own templates (by url) and fonts (by id), and its categories, where it is next to this folder."""
    src = ROOT.parent / "website" / "src"
    if not (src / "data" / "templates.json").is_file():
        return None
    code = (src / "utils" / "templates.ts").read_text("utf-8")
    library = (src / "utils" / "editor" / "font-library.ts").read_text("utf-8")
    return {
        "templates": [one["url"] for one in json.loads((src / "data" / "templates.json").read_text("utf-8"))],
        "fonts": re.findall(r'^    id: "([^"]+)"', library, re.M),
        "categories": re.findall(r'"(\w+)"', re.search(r"TEMPLATE_CATEGORIES = \[(.*?)\]", code, re.S)[1]),
    }


def check_fields(what, entry, required, optional=()):
    """Whether it has every required field; says which are missing or unknown (the website would ignore those)."""
    missing = [one for one in required if one not in entry]
    problems.extend(f"no {one}: {what}" for one in missing)
    problems.extend(f"unknown field {one}: {what}" for one in entry if one not in (*required, *optional))
    return not missing


site = read_site()
if not site:
    print("website not found next to this folder: its own templates, fonts and categories were not checked")

own = {"templates": [], "fonts": []}
for template in manifest["templates"]:
    url = template.get("url", "")
    if url.startswith("/"):
        own["templates"].append(url)
        check_fields(url, template, ["url"], ["name", "category"])
    elif check_fields(url or template, template, ["url", "category", "name"], ["premium"]):
        for lang in LANGS:
            file = url.replace("{lang}", lang)
            need(file)
            need(file.rsplit(".", 1)[0] + ".jpg")
            if not template["name"].get(lang):
                problems.append(f"no {lang} name: {url}")
    problems += [f"unknown language {one}: {url}" for one in template.get("name", {}) if one not in LANGS]
    if site and "category" in template and template["category"] not in site["categories"]:
        problems.append(f"unknown category {template['category']}: {url}")
for font in manifest["fonts"]:
    what = font.get("id") or font
    if "files" not in font:
        own["fonts"].append(font.get("id"))
        check_fields(what, font, ["id"], ["localName"])
    elif check_fields(what, font, ["id", "family", "script", "files", "license", "source"], ["localName", "aliases", "substitutes", "premium"]):
        if site and font["id"] in site["fonts"]:
            problems.append(f"id of one of the website's own fonts: {font['id']}")
        for file in font["files"]:
            if check_fields(what, file, ["url", "size"]) and need(file["url"]) and (PUBLIC / file["url"]).stat().st_size != file["size"]:
                problems.append(f"wrong size: {file['url']}")
for kind, key in (("templates", "url"), ("fonts", "id")):
    keys = [one.get(key) for one in manifest[kind]]
    problems += [f"twice in {kind}: {one}" for one in sorted({i for i in keys if i and keys.count(i) > 1})]
    if site:
        problems += [f"not on the website: {one}" for one in own[kind] if one not in site[kind]]
        for one in site[kind]:
            if one not in own[kind]:
                print(f"website's own, not listed, shown last: {one}")
for file in PUBLIC.glob("*/v*/*"):
    path = file.relative_to(PUBLIC).as_posix()
    # Old folders may hold files no longer listed: only said, not a problem
    if path not in listed and not path.endswith("-OFL.txt"):
        print(f"not listed: {path}")

if problems:
    sys.exit("\n".join(problems))

rules = ""
names = set()
for origin in ORIGINS:
    name = f"manifest.{origin.split('://')[1].split(':')[0].split('.')[0]}.json"
    names.add(name)
    (PUBLIC / name).write_text(json.dumps(manifest, ensure_ascii=False, separators=(",", ":")), "utf-8")
    rules += f"/{name}\n  Access-Control-Allow-Origin: {origin}\n  Cache-Control: public, max-age=300\n"
    print(f"{name} for {origin}")
for old in PUBLIC.glob("manifest.*.json"):
    if old.name not in names:
        old.unlink()
headers = HEADERS.read_text("utf-8")
before, rest = headers.split(START)
HEADERS.write_text(before + START + rules + END + rest.split(END)[1], "utf-8")
print(f"OK: {len(manifest['templates'])} templates, {len(manifest['fonts'])} fonts")
