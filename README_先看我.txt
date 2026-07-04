政策爬虫 Mac 便携版（Apple Silicon）

使用方法：
1. 把整个 policy-crawler-portable-mac-arm64 文件夹复制到 Mac。
2. 双击“启动政策爬虫小程序.command”。
3. 浏览器会自动打开本机页面。通常是 http://127.0.0.1:8765/；如果端口被占用，会自动改用 8766+。进入页面后直接点击开始爬取或生成日报，微信登录会自动检查，需要扫码时才弹出。

如果 macOS 提示没有权限：
1. 双击“首次打不开时运行.command”，或在终端执行：
   chmod +x 启动政策爬虫小程序.command
2. 再双击启动脚本。

说明：
- 本包自带 macOS Apple Silicon Python 运行时、Python 依赖和 Playwright Chromium。
- 不包含邮件发送、Outlook、SMTP 或任何邮件配置。
- 微信登录态保存在 app_data/wechat_state。
- 生成文件保存在 outputs_app。
- PDF 导出建议在 Mac 上安装 LibreOffice；没有 LibreOffice 时通常仍可生成 DOCX/XLSX。
