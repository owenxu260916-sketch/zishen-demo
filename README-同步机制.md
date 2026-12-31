# 自审外部同步版
客户链接: https://owenxu260916-sketch.github.io/zishen-demo/
仓库 index.html 为内嵌数据版, 打开必看, 不依赖 fetch data.json。
每2小时同步: 导出报表后运行 build_data.py 生成 data.json, 再调用 build_embedded() 生成内嵌 index.html, 推送 index.html+data.json 到 zishen-demo main, Pages 自动更新, 链接不变。
金额单位: 人民币元。
