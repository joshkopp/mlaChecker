# MLA Format Checker

Paste an essay or upload a `.docx` and see every MLA 9 problem marked in your own text: heading, title, in-text citations, quotes, fonts, spacing and Works Cited.

**Live:** [joshkopp.github.io/mlaChecker](https://joshkopp.github.io/mlaChecker/)

## How it works

- The checking rules are written in Python (`mla_checker.py`) and run in the browser through [Pyodide](https://pyodide.org/), so essays never leave your device.
- Word documents are read with [mammoth.js](https://github.com/mwilliamson/mammoth.js).
- No build step: it's a single static page.
