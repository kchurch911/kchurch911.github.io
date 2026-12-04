#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""판 번호 찍기 — index.html 과 version.json 에 같은 시각을 심는다.

방문자의 브라우저는 열려 있는 화면의 판 번호(meta site-version)와
서버의 version.json 을 비교한다. 다르면 스스로 새로 받아 온다.
그래서 두 값이 늘 같아야 하고, 올릴 때마다 함께 바뀌어야 한다.

git 의 pre-commit 갈고리가 index.html 이 바뀔 때마다 이 파일을 부른다.
사람이 기억하지 않아도 되게 하려는 것이다.
"""
import io
import json
import os
import re
import sys
from datetime import datetime, timezone

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
INDEX = os.path.join(ROOT, "index.html")
VERSION = os.path.join(ROOT, "version.json")

META_RE = re.compile(r'<meta name="site-version" content="[^"]*">')
HEAD_ANCHOR = '<meta name="theme-color"'


def main():
    stamp = datetime.now(timezone.utc).strftime("%Y%m%d-%H%M%S")

    with io.open(INDEX, encoding="utf-8") as f:
        html = f.read()

    meta = '<meta name="site-version" content="%s">' % stamp

    if META_RE.search(html):
        html = META_RE.sub(meta, html, count=1)
    elif HEAD_ANCHOR in html:
        html = html.replace(HEAD_ANCHOR, meta + "\n" + HEAD_ANCHOR, 1)
    else:
        sys.stderr.write("판 번호를 넣을 자리를 찾지 못했습니다.\n")
        return 1

    with io.open(INDEX, "w", encoding="utf-8", newline="") as f:
        f.write(html)

    with io.open(VERSION, "w", encoding="utf-8", newline="") as f:
        json.dump({"v": stamp}, f, ensure_ascii=False)
        f.write("\n")

    sys.stdout.write("판 번호: %s\n" % stamp)
    return 0


if __name__ == "__main__":
    sys.exit(main())
