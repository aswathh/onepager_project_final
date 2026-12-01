# rendering/  - final schema -> logos -> filled one-pager (.pptx)

| file | job |
|---|---|
| `fill_template.py` | puts the schema into the PowerPoint template (text, tables, logos), per-key validation, report |
| `logo_extractor.py` | finds each company's official website and fetches its logo (company, GTM partners, key customers, competitors) |
| `make_template.py` | generates the template replica (`templates/onepager_template.pptx`) and the test assets |

Run everything from the project root:

    uv run python -m rendering.make_template                         # once: creates templates/ and tests/assets/
    uv run run_onepager.py --init-map --template templates/admin_template.pptx
    uv run run_onepager.py --schema output/final_one_pager.json --template templates/admin_template.pptx --out output/onepagers/<company>.pptx --company-website https://<company-site>

Template changed? Run `--init-map` again (it rewrites `<template>.map.json`) and check the lines marked GUESS.
Missing / wrong logo? Add the site to `company_domains.json` in the project root: {"Company name": "https://official-site"}.
Tests: `uv run python tests/test_onepager_render.py`
