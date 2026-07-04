# GitHub Upload Notes

This folder is the GitHub-ready source subset of the macOS portable package.

Included:
- Application source code, PWA files, tools, configs, docs, skills, launcher scripts, and the report template.

Excluded on purpose:
- `runtime/` portable Python, Playwright browsers, Chromium, and other large binary runtime files.
- `.omx/` local agent state and logs.
- `app_data/` browser/session state such as cookies.
- `outputs_app/` generated reports and crawl outputs.
- Local logs, cache files, environment files, and zip archives.

If you publish a runnable portable build, attach the cleaned full zip as a GitHub Release asset instead of committing it to the repository.
