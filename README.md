# Google Scholar Citation Workbook

This repository contains a reusable Codex Skill for citation-list Excel workbooks. It verifies candidate papers against the corresponding Google Scholar cited-by pages and produces two workbooks:

- a complete A:D workbook with Scholar audit links;
- an `_更新.xlsx` workbook with the entire C/D columns removed and retained rows deterministically shuffled within each sheet.

## Use In Codex

Install or import this repository as a skill, then attach one or more source `.xlsx` files and ask for Google Scholar citation verification. The source files are kept unchanged.

## Use In ChatGPT Web

A public GitHub URL is reference material; it does not automatically install a Skill in a normal ChatGPT conversation. Attach the Excel file and use a prompt like:

```text
Read and follow the SKILL.md in this GitHub repository before processing the attached Excel:
https://github.com/zsslxssc/google-scholar-citation-workbook

Verify each candidate only when it appears in the matching Google Scholar cited-by results, then return both required Excel versions.
```

The conversation must have spreadsheet authoring support and a browser session able to access Google Scholar. Google Scholar may require the user to complete CAPTCHA or wait through a rate-limit cooldown. The workflow never bypasses those controls and never treats an ordinary search result as proof of an effective citation.

The anti-bot rule is strict: use one visible Chrome page at a time, keep at least 8 seconds between Scholar navigations, and stop for CAPTCHA or `Sorry...` rate-limit pages. Do not use parallel tabs, hidden frames, direct requests, spoofed headers, proxy/domain rotation, or other bypasses.

## Included Files

- `SKILL.md`: routing, rules, safety boundaries, and output contract.
- `references/workflow.md`: input schema, Scholar matching, and verification data contract.
- `scripts/prepare_inputs.mjs`: reads and merges supported source workbooks.
- `scripts/build_workbook.mjs`: creates and verifies the complete and `_更新.xlsx` workbooks.
- `agents/openai.yaml`: Codex UI metadata and default invocation prompt.
