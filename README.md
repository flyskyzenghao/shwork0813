# 周日报智能体工具

上海企微日报与周报基础数据本地处理工具，支持 Windows `.exe` 和 macOS `.app`。

日报页会同时输出正常报送日报和周报基础数据日报；后者在“申报结果”表格最后增加日吸粉量总计、其中-营服电话确认、其中-在线签约三项数据。周报工作台已集成到程序中，待周报口径确认后启用生成。

## macOS 构建

仓库内的 `.github/workflows/build-macos.yml` 会在 GitHub Actions 的 macOS runner 上自动构建 `.app`，并上传 zip artifact。

构建完成后进入仓库的 **Actions** → **Build macOS App** → 选择运行记录 → 下载 `shanghai-qywx-daily-tool-macOS`。

## 使用说明

请查看 [`docs/使用说明.txt`](docs/使用说明.txt) 和 [`docs/GitHub Actions打包流程-上海企微日报macOS.md`](docs/GitHub%20Actions%E6%89%93%E5%8C%85%E6%B5%81%E7%A8%8B-%E4%B8%8A%E6%B5%B7%E4%BC%81%E5%BE%AE%E6%97%A5%E6%8A%A5macOS.md)。
