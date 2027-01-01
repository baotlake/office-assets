#!/usr/bin/env python3
"""Downloads the premium fonts, unchanged, with their license texts (see README.md).

Only fonts under the SIL Open Font License: it lets them be part of a paid
plan, but not be sold by themselves, and the license has to come with them.
"""
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor

from common import ROOT

OUT = ROOT / "public" / "fonts" / "v1"
BASE = "https://raw.githubusercontent.com/google/fonts/{commit}/ofl/{folder}/{file}"
COMMIT = "d50d12f162efc7bde4ce60f64b03949c56c9f317"

# Static files only: the editor lists one style per file
FONTS = {
    "zcoolxiaowei": ["ZCOOLXiaoWei-Regular.ttf"],
    "zcoolqingkehuangyou": ["ZCOOLQingKeHuangYou-Regular.ttf"],
    "zcoolkuaile": ["ZCOOLKuaiLe-Regular.ttf"],
    "mashanzheng": ["MaShanZheng-Regular.ttf"],
    "longcang": ["LongCang-Regular.ttf"],
    "kleeone": ["KleeOne-Regular.ttf", "KleeOne-SemiBold.ttf"],
    "shipporimincho": ["ShipporiMincho-Regular.ttf", "ShipporiMincho-Bold.ttf"],
    "zenmarugothic": ["ZenMaruGothic-Regular.ttf", "ZenMaruGothic-Bold.ttf"],
    "poppins": ["Poppins-Regular.ttf", "Poppins-Italic.ttf", "Poppins-Bold.ttf", "Poppins-BoldItalic.ttf"],
    "lato": ["Lato-Regular.ttf", "Lato-Italic.ttf", "Lato-Bold.ttf", "Lato-BoldItalic.ttf"],
    "greatvibes": ["GreatVibes-Regular.ttf"],
    "pacifico": ["Pacifico-Regular.ttf"],
}


def fetch(job):
    folder, file = job
    name = f"{folder}-OFL.txt" if file == "OFL.txt" else file
    url = BASE.format(commit=COMMIT, folder=folder, file=urllib.parse.quote(file))
    with urllib.request.urlopen(url, timeout=60) as response:
        data = response.read()
    if file == "OFL.txt" and b"SIL OPEN FONT LICENSE" not in data.upper():
        raise SystemExit(f"{folder} is not under the Open Font License")
    (OUT / name).write_bytes(data)
    return name, len(data)


if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    jobs = [(folder, file) for folder, files in FONTS.items() for file in [*files, "OFL.txt"]]
    with ThreadPoolExecutor(8) as pool:
        for name, size in pool.map(fetch, jobs):
            print(f"{size:>10}  {name}")
