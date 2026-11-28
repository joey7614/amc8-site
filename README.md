# AMC 8 LAN Curriculum

Run `python serve.py 8787`, then open http://localhost:8787 . Other devices on the same network use this computer's LAN IP and port 8787.

## Content and builds

- The original course comes from a Word file that is not included in this repository. `build.py` looks for it in your Downloads folder, or at the path in the `AMC8_SRC` environment variable. The generated `index.html` works without it. The three `clarity_u*.json` overlays contain the complete wording audit for all 55 base lessons and all 15 number-theory labs. They are applied before loading bridges, so rebuilding does not restore ambiguous original text. The Word file is preserved.
- `bridge_u1_u3.json`, `bridge_u4_u5.json`, and `bridge_u6_u10.json` store original bridge content keyed by lesson ID.
- Each lesson in Units 1–9 adds 2 worked examples and 9 progressive exercises (3 at each level). Unit 10 retains 2 examples and 6 short strategy drills per lesson; these do not replace a full mock exam. The bridge bank contains 110 examples and 480 exercises, 590 items in total.
- All website text is English. Levels 1–3 describe the teaching progression, not official contest ratings.
- `past_connections.json` and verified bridge references connect lessons to selected historical questions, with prerequisites. Public papers from 2016, 2018, 2019, 2020, 2022, and 2023 were consulted. Past contest problems are accessed through external links. Bridge problems are original and are not presented as historical AMC questions.

Install the build dependency with `python -m pip install python-docx`, then run `python build.py`. This rebuilds both `data.json` and the self-contained `index.html`. Refresh the browser; the server does not need to restart. The build rejects untranslated Chinese content.

With the server running, run `python -m unittest discover -s . -p "test_*.py"` to check content structure, English-only output, and the actual 8787 response.

Bridge hints and solutions start collapsed and open individually. The top answer button controls original course answers and does not reveal bridge solutions.

Digit-numeral questions define the digit range and place values explicitly. Multiplication uses × where adjacency could be misread. Domains, inclusive endpoints, ordering, geometry positions, and random experiments are stated in the questions. Remainder teaching notes distinguish a multiple of 9 from remainder 9 and allow for a nonrepeating prefix before a power cycle.

## Publish (public + LAN)

Double-click `publish.bat` (or run `py -3 publish.py`). It rebuilds, runs the tests, uploads only `index.html` to the Cloudflare Pages project `jlamc`, then verifies that https://jlamc.pages.dev/ and http://localhost:8787 match the local build (ignoring the analytics script Cloudflare injects). The LAN server on port 8787 must be running. `--check` only compares; `--dry-run` builds and tests without uploading. One-time setup: `npm install -g wrangler`, then `wrangler login`.
