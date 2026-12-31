# 自审外部同步版

## 文件
- index.html：页面模板，运行时 fetch data.json 渲染（托管版用）
- data.json：当前数据（2026-12-01至12-30推直播220条，2026-12-31 22:12轮）
- index-standalone.html：单文件版（数据内嵌），临时链接用
- build_data.py：报表 xlsx -> data.json + 单文件版

## 同步机制（每2小时）
现有同步 cron（douyin-backend-daily-sync）每轮导出报表后追加一步：
python3 ~/workspace/zishen-external/build_data.py <推直播xlsx> <推商品xlsx>
然后推送 data.json（及 index.html 变更时）到托管。改 cron 需无畏确认后由主 agent 执行。

## 托管现状
- 临时：Muse 内置文件存储单文件链接，2027-01-02 过期，数据不自动更新。
- 长期推荐 GitHub Pages：现有仓库 douyin-material-diagnosis 为私有，免费档 Pages 需公开仓库；新建公开仓库或改可见性须无畏确认（真实数据将公开可查，与不脱敏决定一致但仓库层面也公开）。
- Vercel/Netlify 需无畏账号授权，未擅自注册。
