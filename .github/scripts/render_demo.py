#!/usr/bin/env python3
"""Turns demo.log (real output captured by the Demo workflow) into an animated terminal
picture, .github/assets/demo.svg, and makes sure the README shows it.

Lines that start with "$ " are commands; every other line is output.
Standard library only.
"""
import datetime
import html
import os
import re
import sys

ROOT = os.getcwd()
LOG = sys.argv[1] if len(sys.argv) > 1 else "demo.log"
TITLE = sys.argv[2] if len(sys.argv) > 2 else os.path.basename(ROOT)
MAX_LINES = 26
WIDTH = 96
ANSI = re.compile(r"\x1b\[[0-9;?]*[A-Za-z]")
GOOD = re.compile(r"(\bPASS(ED)?\b|\bpassed\b|✓|✔|^\s*OK\b|^ok\b|\bSUCCESS\b|\bpass [1-9])", re.I)
BAD = re.compile(r"(\bFAIL(ED|URE)?\b|✕|✖|\bERROR\b)")
ZERO_BAD = re.compile(r"\b(0 failed|fail 0|0 failures|0 errors|failed: 0|0 fail)\b", re.I)
HEAD = re.compile(r"(^=+|^#+ |\bPHASE \d|^\[\d/\d\])")


def load():
    raw = open(LOG, encoding="utf-8", errors="replace").read()
    lines = []
    for ln in raw.splitlines():
        ln = ANSI.sub("", ln).rstrip()
        if not ln.strip() or set(ln.strip()) <= set("=-─━"):
            continue
        ln = ln.replace("\t", "  ").replace(ROOT + "/", "").replace(ROOT, ".")
        lines.append(ln if len(ln) <= WIDTH else ln[:WIDTH - 3] + "...")
    if len(lines) > MAX_LINES:
        cut = len(lines) - MAX_LINES + 1
        keep_tail = 6
        lines = lines[:MAX_LINES - keep_tail - 1] + ["... (%d more lines)" % cut] + lines[-keep_tail:]
    return lines


def colour(ln):
    e = html.escape(ln)
    if ln.startswith("$ "):
        return '<tspan fill="#7ee787">$</tspan><tspan fill="#e6edf3" font-weight="700">%s</tspan>' % e[1:]
    if ln.startswith("... ("):
        return '<tspan fill="#6e7681">%s</tspan>' % e
    if BAD.search(ln) and not ZERO_BAD.search(ln):
        return '<tspan fill="#ff7b72">%s</tspan>' % e
    if GOOD.search(ln):
        return '<tspan fill="#3fb950">%s</tspan>' % e
    if HEAD.search(ln.strip()):
        return '<tspan fill="#79c0ff" font-weight="700">%s</tspan>' % e
    return '<tspan fill="#c9d1d9">%s</tspan>' % e


def svg(lines):
    stamp = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
    h = 60 + 21 * len(lines) + 40
    out = ['<svg xmlns="http://www.w3.org/2000/svg" width="980" height="%d" viewBox="0 0 980 %d" role="img" aria-label="%s">'
           % (h, h, html.escape(TITLE)),
           '<style>.l{opacity:0;animation:s .2s ease-out forwards}@keyframes s{to{opacity:1}}'
           'text{font-family:Consolas,"DejaVu Sans Mono",Menlo,monospace;font-size:13.5px;white-space:pre}</style>',
           '<rect width="980" height="%d" rx="10" fill="#0d1117"/>' % h,
           '<rect width="980" height="34" rx="10" fill="#161b22"/><rect y="24" width="980" height="10" fill="#161b22"/>',
           '<circle cx="20" cy="17" r="6" fill="#ff5f56"/><circle cx="40" cy="17" r="6" fill="#ffbd2e"/>'
           '<circle cx="60" cy="17" r="6" fill="#27c93f"/>',
           '<text x="490" y="22" text-anchor="middle" fill="#8b949e" font-size="13">%s</text>' % html.escape(TITLE)]
    for i, ln in enumerate(lines):
        out.append('<text class="l" x="20" y="%d" xml:space="preserve" style="animation-delay:%.2fs">%s</text>'
                   % (60 + 21 * i, 0.3 + 0.18 * i, colour(ln)))
    out.append('<text x="960" y="%d" text-anchor="end" fill="#6e7681" font-size="11">Recorded by GitHub Actions · %s</text>'
               % (h - 14, stamp))
    out.append("</svg>")
    return "\n".join(out) + "\n"


BLOCK = ('<!-- polish:demo:start -->\n'
         '<p align="center"><img src=".github/assets/demo.svg" alt="Live run of this lab" width="90%"></p>\n'
         '<p align="center"><sub>Real output, recorded automatically by GitHub Actions on every change '
         '(<a href=".github/workflows/demo.yml">demo workflow</a>)</sub></p>\n'
         '<!-- polish:demo:end -->\n\n')


def readme():
    for name in ("README.md", "readme.md"):
        p = os.path.join(ROOT, name)
        if os.path.exists(p):
            txt = open(p, encoding="utf-8").read()
            if "<!-- polish:demo:start -->" in txt:
                new = re.sub(r"<!-- polish:demo:start -->.*?<!-- polish:demo:end -->\n*", BLOCK.replace("\\", "\\\\"), txt, flags=re.S)
            else:
                m = re.search(r"(?m)^(<!-- polish:toc:start -->|## )", txt)
                new = (txt[:m.start()] + BLOCK + txt[m.start():]) if m else (txt.rstrip("\n") + "\n\n" + BLOCK)
            if new != txt:
                open(p, "w", encoding="utf-8", newline="\n").write(new)
            return


def main():
    lines = load()
    if not lines:
        print("demo.log is empty - nothing to draw")
        return 1
    os.makedirs(os.path.join(ROOT, ".github", "assets"), exist_ok=True)
    open(os.path.join(ROOT, ".github", "assets", "demo.svg"), "w", encoding="utf-8", newline="\n").write(svg(lines))
    readme()
    print("demo.svg written (%d lines)" % len(lines))
    return 0


if __name__ == "__main__":
    sys.exit(main())
