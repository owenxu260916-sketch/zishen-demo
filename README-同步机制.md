# 自审外部完整版
客户链接: https://owenxu260916-sketch.github.io/zishen-demo/
完整功能: 投放概览/经营盘面/素材明细/预测看板/素材库诊断/对标爆款。
index.html 内嵌首屏数据兜底, 打开必渲染; 同时 fetch data.json 用最新数据, fetch 失败不空白。
每2小时同步: 导出报表后运行
python3 build_data.py <推直播xlsx> <推商品xlsx> <上期推直播xlsx>
生成 data.json 并用 template.html 生成内嵌 index.html, 推送 index.html+data.json+template.html+build_data.py 到 zishen-demo main, Pages 自动更新, 链接不变。
金额单位: 人民币元。上传预测在浏览器本地读时长, 不存服务器。
