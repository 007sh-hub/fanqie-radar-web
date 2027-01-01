# 旧句子·番茄扫版工作台 (v1.1.2)

零成本、零服务器、每日自动更新的番茄小说黑马增量扫榜工作台。

- **在线工作台（Cloudflare Pages）**：https://fanqie-radar-web-6gh.pages.dev/
- **GitHub 仓库**：https://github.com/007sh-hub/fanqie-radar-web
- **自动更新计划**：每日北京时间 `08:30`（UTC `00:30`）由 GitHub Actions 自动抓取并更新 `data/today.json`

## 文件说明
- `index.html`：单文件零依赖可视化工作台（支持自动读取 `./data/today.json` 与 `./data/yesterday.json`，缺失时自动回退至 20 本演示快照；云端加载与手动导入 JSON 时均自动检测缺字数并联动「缺字数也判黑马」开关）
- `daily_report.py`：本地增量对比与 3-Sheet Excel（`.xlsx`）日报脚本，兼容 Python 3.9+，零强制第三方依赖
- `.github/workflows/daily_scrape.yml`：每日定时调用 `WindXRan/fanqie-radar` 抓取并合并更新 `data/today.json`
- `部署与定时运行教程.md`：完整安装、macOS/Windows 每日定时、Cloudflare Pages / 腾讯云 EdgeOne Pages 部署与报错速查表

## 快速预览
直接双击打开 `index.html` 即可体验演示快照；如需加载真实 `./data/today.json`，请访问线上固定网址，或在本地启动静态服务：

```bash
python3 -m http.server 8080
# 浏览器打开 http://127.0.0.1:8080
```

## 常用配置
编辑 `index.html` 顶部的 `CONFIG`：
- `brandName`：修改为你自己的笔名或工作室名称
- `accessPasscode`：留空 `''` 直接进入；填入暗号后需输对口令才能查看榜单（注：公开仓库中源码可见，如需私密暗号请将仓库改为 Private）

## 数据范围说明
- 当前上游开源采集器 `WindXRan/fanqie-radar` 覆盖男频 / 女频的阅读榜与新书榜（共约 740 本），不含短篇、飙升榜及部分扩展字段（如字数、评分、收藏数、上架时间、标签、简介），缺失字段在界面中显示为 `—`。
- 建库第 1 天暂无 `yesterday.json`，从第 2 天 `08:30` 自动抓取后开始展示真实排名变化与在读日增量。
