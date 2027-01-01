# 旧句子·番茄扫版工作台 (v1.1.0)

零成本、零服务器、每日自动更新的番茄小说黑马增量扫榜工作台。

## 文件说明
- `index.html`：单文件零依赖可视化工作台（支持自动读取 `./data/today.json` 与 `./data/yesterday.json`，缺失时自动回退至 20 本演示快照）
- `daily_report.py`：本地增量对比与 3-Sheet Excel（`.xlsx`）日报脚本，兼容 Python 3.9+，零强制第三方依赖
- `.github/workflows/daily_scrape.yml`：每日北京时间 `08:30` 自动调用 `WindXRan/fanqie-radar` 抓取并合并更新 `data/today.json`
- `部署与定时运行教程.md`：完整安装、macOS/Windows 每日定时、Cloudflare Pages / 腾讯云 EdgeOne Pages 部署与报错速查表

## 快速预览
直接双击打开 `index.html` 即可体验；如需加载真实 `./data/today.json`，请通过静态托管网址或本地 HTTP 服务访问：

```bash
python3 -m http.server 8080
# 浏览器打开 http://127.0.0.1:8080
```

## 常用配置
编辑 `index.html` 顶部的 `CONFIG`：
- `brandName`：修改为你自己的笔名或工作室名称
- `accessPasscode`：留空 `''` 直接进入；填入暗号后需输对口令才能查看榜单
