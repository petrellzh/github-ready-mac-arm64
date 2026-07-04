# Yesterday Brief Flow

Historical archive for the 20260527 brief workflow. The operational rules, selection gate, and validation checklist have been integrated into `../SKILL.md`; future daily runs should follow `SKILL.md` directly and do not need to read this file unless auditing the original example.

## Daily Execution Standard

- Daily brief recrawls and rerenders use `--parallel-workers 8` by default.
- Only reduce to `--parallel-workers 1` for troubleshooting, deterministic replay, or when the user explicitly requests serial execution.
- Use `--parallel-workers 0` only when the user explicitly wants CPU/source-count auto mode instead of the daily fixed default.

## Reference Output

Reference directory: `D:/LZH/codex/government_policy/outputs_refresh_20260527_daily`

Reference final report:

- File: `outputs_refresh_20260527_daily/科研信息简报_今天_20260527.pdf`
- Runtime DOCX: `outputs_refresh_20260527_daily/.runtime/科研信息简报_今天_20260527.docx`
- Window: `2026-05-26 08:00 至 2026-05-27 08:00`
- Overview: `本期共收录：行业热点 4 条；政策信息 3 条。首页精选展示：行业热点 3 条；政策信息 3 条。`
- No case section because no strict case passed that day.

These counts are a historical example from the 20260527 report, not a quota or default target for future runs.

## Reference Selected Items

Industry hotspots:

1. `精读华为“韬（τ）定律”论文：逻辑折叠、AI提速与投资转向｜甲子光年`
2. `3.4 亿、540P 算力大单`
3. `具身智能迎来量产和应用双爆发 我国人工智能发展进入快速增长阶段`
4. `强大产业链体系支撑！我国人形机器人全球市场占比超八成`

Policy information:

1. `重磅发布！AI 芯片安可测评结果：华为海思、阿里平头哥、海光、沐曦、摩尔线程、壁仞、天数智芯`
2. `AI+行业场景落地选型指南`
3. `北京：征集2027年度国家自然科学基金区域创新发展联合基金（北京）指南需求的通知`

Case information:

- Omitted because no candidate met the strict case standard. Future reports should still evaluate case candidates and include qualified strict cases.

## Candidate-To-Report Gate

The 20260527 candidate bundle had more candidates than the final report:

- Candidate bundle: `external_records=7`, `policy_items=3`, `case_records=7`.
- Manual summary: `external_records=4`, `policy_items=4`, `case_records=0`.
- Final report: `external_records=4`, `policy_items=3`, `case_records=0`.

Therefore, never treat candidate counts as report counts. The final report is controlled by selected manual summary entries plus the program's link/window/report gate.

Also, never treat the 20260527 output counts as a standing quota. Future reports should be selected by content quality, relevance, and action value; the final number of industry or policy items may be higher or lower than this reference day.

For future runs, keep the stable principle but use safer metadata:

- Include `title` and `url` for every manual-summary item.
- Keep `case_records` empty only when no strict case candidate passes. Include strict cases when they match the case rules below.
- If one manual-summary item cannot map to a current candidate, it should simply not appear.

## Industry Hotspot Selection

Prefer industry-hotspot items that are useful for research management or project planning:

- Domestic AI chip architecture, system-level compute,国产算力, AI infrastructure.
- Public computing center, 智算中心,算力服务, server or data-center procurement clues.
- Embodied intelligence, humanoid robotics, robotics industry chain, intelligent manufacturing.
- Cloud/database/security-reliability infrastructure where it affects project platform or procurement decisions.

Reject:

- Parent-child science, free registration, festivals, public science shows, community events.
- Stock-market-only content and ETF fund-flow stories unless they contain actionable industrial/project implications.
- Search/list/landing pages.
- Titles that only occur in related-article blocks.
- Inner article section headings such as `二、...`.

## Policy Information Selection

Prefer policy-like items with action value:

- Funding or project guide demand collection.
- Evaluation/testing result lists that affect product selection, procurement, platform construction, or project acceptance.
- AI application scenario selection guidance when it helps project proposal design and performance-indicator writing.
- Research project management, platform/qualification declaration, maintenance, evaluation, awards, subsidies.

Reject:

- Generic news commentary with no application or management action.
- Training camps, public lectures, children's study activities, procurement process notices, personnel notices.
- Medical-health policies unless the user explicitly asks to include them.

## Case Information Selection

For the yesterday workflow, case section is strict by default.

Include cases automatically when the item is a strict case:

- Research funding misconduct: `套取科研经费`, `违规使用科研经费`, `科研经费`, `经费管理`, `资金使用`.
- Research integrity or discipline: `科研诚信`, `学术不端`, `处理决定`, `案件通报`, `通报`, `问责`, `追回`, `违规`, `处罚`, `失信`, `骗补`, `撤销`, `负面清单`.
- Official source or trusted repost of an official handling decision.

Do not include:

- `优秀案例`, `示范`, `典型`, `经验做法`, `先进经验` when they are only positive industry examples.
- Forum activity collection, industrial development reporting, platform promotion, application notices, ordinary policy notices.

## Validation Checklist

Before completion:

- Final report has no `3. 案例信息` section only when no strict case passes.
- If a case section exists, every case must match the strict funding/integrity/handling-decision rules above.
- Overview reflects the actual selected entries. Do not force industry 4 / policy 3 just because the reference day had those counts; use the reference only as an example of concise presentation.
- Summary page shows top 3 per visible section.
- Detail page includes all selected entries.
- No irrelevant public activity or medical-health item appears.
- Every report link returns HTTP status below 400.
- Every fetched page title strongly matches the report title.
