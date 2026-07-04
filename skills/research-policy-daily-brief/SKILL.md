---
name: research-policy-daily-brief
description: Use when generating or rerendering the user's Chinese research-policy daily brief in D:/LZH/codex/government_policy, especially for recrawl, manual-summary rebuild, section-gating repair, and crawl-to-PDF workflow correction.
---

# Research Policy Daily Brief

## Baseline

Use `outputs_refresh_20260527_daily` as the workflow reference, not as a standing count target.

- Daily reruns normally use `--parallel-workers 8`.
- Use `--repair-only` for editorial fixes unless the user explicitly wants a fresh recrawl.
- Always precheck WeChat login state before a full recrawl.

## Core Rule Changes

These are hard rules and must stay aligned with the program:

- `案例信息` keeps negative/accountability cases only.
- Positive cases do not enter `案例信息`, even if they are official or government-backed.
- List-publicity items do not enter either `政策信息` or `案例信息`.
- This includes result-publicity or shortlist news such as:
  - `示范园区`
  - `示范基地`
  - `示范企业`
  - `典型案例`
  - `优秀案例`
  - `入选企业`
  together with `名单公布 / 名单公示 / 入选名单 / 企业名单 / 上榜` style framing.

## Workflow

1. Resolve the report date and output directory, usually `outputs_refresh_YYYYMMDD_daily`.
2. If the issue is only section placement, summary text, or link replacement, reuse cache and rerender with `--repair-only`.
3. If the user asks to recrawl:
   - Verify `wechat_state/storage_state.json` exists.
   - Verify the stored state can still reach the WeChat backend homepage and obtain a token.
   - If login is expired or cannot be confirmed quickly, stop and ask the user to rescan.
4. Read:
   - `.runtime/intelligence_items_latest.json`
   - `.runtime/简报候选包_*.json`
   - `.runtime/codex_manual_summary_YYYYMMDD_daily.json`
5. Select entries by content quality and action value, not by matching a historical quota.
6. Write `.runtime/codex_manual_summary_YYYYMMDD_daily.json` with exact `title` and `url` for every selected item.
7. Rerender with:

```powershell
py -3 gov_policy_agent.py --output-dir .\outputs_refresh_YYYYMMDD_daily --repair-only --disable-playwright-repair --disable-llm-review --manual-summary-json .\outputs_refresh_YYYYMMDD_daily\.runtime\codex_manual_summary_YYYYMMDD_daily.json --strict-report-narratives --enable-wechat-search --as-of YYYY-MM-DD --cookie-dir .\wechat_state --parallel-workers 8 --verbose *> .\rerender_YYYYMMDD_daily_yesterday_flow.log; exit $LASTEXITCODE
```

## Source Structure

Current report sources are split into three families:

- Official policy/institutional sites from `config/sources.json`
- WeChat accounts from `config/wechat_accounts.json`
- External search/media expansion handled by crawler code

Case-official search is a special path and is not the same as ordinary policy-site crawling.
Trusted case-repost WeChat sources currently include 北京国际科技创新中心, 财政资金申请, and 精准汇.

Disabled-source rule:

- `www.ccf.org.cn` and `rsj.beijing.gov.cn` are disabled sources.
- Do not re-enable, recrawl, repair, or manually promote items from these two domains.
- If cached candidates or manual-summary entries still point to these domains, remove them instead of fixing selectors or links.

## Policy Information Rules

Keep items in `政策信息` only when they have real management or action value, for example:

- Funding, declaration, demand collection, guide release
- Evaluation, testing, acceptance, qualification, platform, awards, subsidy, maintenance
- Procurement-reference, platform-construction, or project-management value

Reject from `政策信息`:

- Generic commentary with no management action
- Training, lectures, public events, personnel notices, procurement process notices
- Medical-health policies unless the user explicitly asks for them
- Research-integrity warning/discipline articles whose main value is warning cases rather than process guidance
- Positive list-publicity items such as `示范园区 / 示范基地 / 示范企业 / 典型案例 / 优秀案例 / 入选企业`名单公布、公示、上榜类新闻

Additional WeChat policy rule:

- Final WeChat policy items must belong to Beijing, Shandong, Jiangsu, Shaanxi, or central ministries / subordinate units.

Manual-summary rule:

- A policy-worthy item originally caught in `case_records` or `external_records` may be promoted into `policy_items`.
- A positive list-publicity item must not be promoted into `政策信息`.

## Case Information Rules

`案例信息` is negative-only.

Keep cases only when all of the following are true:

- The item is tied to government research projects, research platforms, research funding, labs, pilots, or formal accountability.
- The item is negative or accountability-oriented.
- The item reflects research-integrity, funding misuse,违规, 问责, 通报, 处理决定, 撤销, 追回, or similar negative governance content.

Typical valid case signals:

- `科研诚信`
- `学术不端`
- `案件通报`
- `处理决定`
- `违规`
- `问责`
- `失信`
- `套取科研经费`
- `违规使用科研经费`
- `追回`
- `撤销`

Do not include in `案例信息`:

- Any positive case, showcase, best-practice, or demonstration story
- Any result-publicity or shortlist article
- Enterprise/vendor landing stories
- Government large-model guidance or action-plan pieces whose main value is policy direction
- Generic industry reporting, platform promotion, or ordinary notices

Manual-summary rule:

- A positive case must not be promoted into `案例信息`.
- A list-publicity item must not be promoted into `案例信息`.

## Candidate-To-Report Gate

Candidate counts are not report counts.

- Every final daily brief must use a Codex-authored .runtime/codex_manual_summary_YYYYMMDD_daily.json.
- If the manual summary file is missing, stop after candidate-bundle generation and do not treat the brief as finished.
- The rendered report is controlled by the selected manual-summary entries plus link/window/narrative gates.
- If one manual-summary item cannot map to a current candidate, let it drop out.
- Do not hand-edit `.runtime/intelligence_items_latest.json` to repair section placement.
- Do not accept a generated brief whose rendered counts are zero while the candidate bundle is non-empty.

## Validation

Before claiming the brief is done:

- Parse the generated DOCX under `.runtime`.
- Confirm the case section appears only when qualified negative/accountability cases exist.
- Confirm positive cases and list-publicity items are absent from both `政策信息` and `案例信息`.
- Confirm summary-page counts match detailed-page counts.
- Extract every `新闻链接` and verify it returns HTTP status below 400.
- For normal web pages, require the page title to strongly match the report title.
- If the user asks to send the daily brief after generation, use `send-daily-brief-email` for the Outlook send step and require its Sent Items verification before claiming completion.
- Do not background the task before the brief and requested email both succeed.
- If code changed, run:

```powershell
py -3 -m py_compile gov_policy_agent.py
py -3 -m unittest tests.test_gov_policy_agent
```

## Common Fixes

- If a positive case appears in `案例信息`, remove it; do not rewrite it into a positive case summary.
- If a shortlist/result-publicity item appears in `政策信息` or `案例信息`, remove it instead of reclassifying it.
- If a research-integrity warning article sits in `政策信息`, move it into `案例信息` only when it is a real negative/accountability case.
- If WeChat did not actually crawl, say so explicitly; do not imply WeChat coverage.

## Response

Finish with the PDF path, final counts, and link-validation result. Keep the response concise.
