# Verification Workflow and Data Contract

Read this reference when executing the Scholar verification stage or constructing `verified_results.json`.

## Input Recognition

A supported sheet has two sections:

1. A customer-paper section near the top. The reference text is normally in `A2`; the customer title may be in `C2` and can be absent from newer compact files.
2. A citing-paper section whose first-column header contains both `引用` and `论文名称`. Candidate rows begin immediately below it. Columns normally contain candidate title, journal, and optional domain.

For compact APA-only files, the customer title may be absent from `C2`. Extract it from the text after the author-year marker and before the `arXiv preprint`/`bioRxiv preprint` marker. When merging versions whose sheet names are not stable, use `--merge-by customer-title`; retain the first source sheet name as the output sheet name and merge candidates by normalized title.

Merge by stable sheet name. Fill a missing customer title from another input with the same sheet name. If two non-empty normalized customer titles conflict, stop instead of merging them.

Within a sheet, the normalized candidate title is the relationship key. Later input files win for non-empty display title and journal fields; preserve any non-empty domain found in any input. Do not deduplicate across customer-paper sheets.

## Scholar Resolution

### Anti-bot safety is mandatory

Use only the user's visible Chrome session and normal top-level navigation. Work serially, one customer paper at a time, with at least an 8-second gap between Scholar navigations. Do not use parallel tabs, hidden iframes, direct HTTP/XHR/fetch scraping, header spoofing, proxy or regional-domain rotation, or any other rate-limit evasion. Save a checkpoint after every completed sheet. Stop immediately on CAPTCHA, `Sorry...`, or an automated-query warning; ask the user to complete visible verification and resume only after the required cooldown.

For each customer paper:

1. Search its exact title in Google Scholar through the user's Chrome session.
2. Match the result by normalized title, lead author, year, and venue. Record the result's cluster/cites identifier and cited-by URL.
3. If more than one result is an exact identity match, collect cited-by results from each and union them.
4. Visit cited-by pages using the `start` parameter in increments of 10 until no next page exists.
5. Capture each result title and title URL. Record the displayed total and number of page rows. Google Scholar can show two result rows with the same normalized title; reconcile page-row totals before title deduplication.

Keep request frequency low. Use normal top-level Chrome navigation only: one page at a time with an 8-15 second gap, no parallel tabs, hidden iframes, XHR/fetch scraping, header spoofing, or regional-domain rotation. A transient loading state is not a CAPTCHA: verify the page text or screenshot before asking the user to intervene. Save the verified-results checkpoint after every sheet so a pause never discards completed work.

If Google Scholar shows `Sorry...` with an automated-query warning, treat it as a rate-limit block rather than a parsing error. Stop all navigation, preserve the current checkpoint, and wait at least 15 minutes before retrying. If a visible CAPTCHA is presented, ask the user to complete it in Chrome and then resume from the interrupted sheet. Never attempt to bypass, solve, or evade Google's anti-abuse controls.

## Matching

Use the same normalization on input and Scholar titles:

- Unicode NFKC.
- Lowercase.
- Convert Unicode dash variants to `-`.
- Remove a leading result tag such as `[PDF]`, `[HTML]`, or `[CITATION]`.
- Replace remaining punctuation with spaces, collapse whitespace, and trim.

Retain only exact equality after normalization. Store the Scholar title as audit data even when the input display title is used in the workbook.

## `verified_results.json`

The builder expects:

```json
{
  "generatedAt": "2026-08-26T00:00:00.000Z",
  "totalRetained": 1,
  "totalRejected": 1,
  "sheets": [
    {
      "sheetName": "S001",
      "customerCitation": "Customer paper reference",
      "customerTitle": "Customer paper title",
      "customerCitedByUrl": "https://scholar.google.com/scholar?cites=123...",
      "scholarDisplayedCitationCount": 25,
      "inputCount": 2,
      "retained": [
        {
          "title": "Verified citing paper title",
          "journal": "Journal name",
          "domain": "journal.example",
          "verificationUrl": "https://scholar.google.com/scholar?cites=123...&q=Verified+...",
          "scholarTitle": "Verified citing paper title",
          "scholarHref": "https://publisher.example/article"
        }
      ],
      "rejected": [
        { "title": "Candidate absent from cited-by results" }
      ]
    }
  ]
}
```

The `verificationUrl` must point to the corresponding cited-by query and include the candidate title in `q`. Keep rejected rows in the temporary audit JSON, not in the final workbook.

## Dual Workbook Output

The standard builder invocation produces two `.xlsx` files from the same `verified_results.json`:

```bash
node build_workbook.mjs \
  --input verified_results.json \
  --output full.xlsx \
  --output-stripped XX_合并_谷歌学术已生效引用清单_更新.xlsx \
  --shuffle-seed google-scholar-citation-workbook-v1 \
  --preview-dir previews
```

The complete workbook retains the existing A:D structure, metadata, domains, Scholar verification links, and verified candidate order. The stripped workbook deletes the entire C and D columns from each sheet, including the metadata and detail sections, leaving only A:B (`客户文章参考文献`/`已生效数量` and `引用该客户文章的论文名称`/`期刊名称`). It contains the same retained rows, but shuffles them independently per sheet with a deterministic Fisher-Yates permutation. The effective seed is content-derived from customer titles, sheet names, and normalized candidate titles, combined with the optional `--shuffle-seed`; repeated runs on the same inputs therefore produce the same order.

The builder remains backward compatible with the legacy `--output`-only invocation, which writes only the complete workbook. The Skill's normal workflow must pass both output paths and treat the two files as one result set.
