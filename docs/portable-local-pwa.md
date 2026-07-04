# Portable Local PWA Crawler

This folder can be copied to another Windows or macOS computer. The local PWA runs the crawler on that computer and does not include any email sending features.

## Windows

```powershell
powershell -ExecutionPolicy Bypass -File .\install_deps.ps1
.\启动政策爬虫小程序.cmd
```

## macOS

```bash
chmod +x install_deps.command 启动政策爬虫小程序.command
./install_deps.command
./启动政策爬虫小程序.command
```

The app opens `http://127.0.0.1:8765/`.

## Local Data

- `app_data/wechat_state/`: WeChat login state
- `outputs_app/`: generated reports

## Included

- WeChat login launch
- Daily crawl launch
- Live status and logs
- Generated PDF/DOCX/XLSX downloads

## Excluded

- Outlook sending
- SMTP sending
- Email configuration
- Codex plugin paths
- Machine-specific paths such as `D:\LZH\codex\government_policy`
