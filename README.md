# 樱桃云订单导出工具

这个工具用于在还没拿到开发 API 前，把樱桃云订单中心的数据导出到本地 Excel。

## 安装依赖

```powershell
npm.cmd install
```

## 导出订单列表

```powershell
npm.cmd run export:orders
```

脚本会打开浏览器：

1. 如果没有登录，请先手动登录樱桃云。
2. 进入订单中心后，确认筛选条件是你要导出的范围，比如所有历史订单。
3. 建议把右下角页大小设为 `100 条/页`，这样总页数更少。
4. 回到终端，按回车开始导出。

新版脚本会在每一页内自动横向和纵向滚动表格，尽量采集右侧、下方未显示出来的字段和订单行，然后继续翻到下一页。

导出结果会保存到：

```text
exports/orders-时间戳.xlsx
```

如果只想先测试前几页，可以这样运行：

```powershell
$env:MAX_PAGES=3
npm.cmd run export:orders
```

确认字段完整后，再去掉 `MAX_PAGES` 导出全部历史订单。

## 合并网页自带 CSV

如果你已经从网页按时间段或页数下载了多个 CSV，可以把它们放到一个目录，例如：

```text
exports/csv/
```

然后运行：

```powershell
npm.cmd run merge:csv -- exports/csv
```

合并后的 Excel 会保存到：

```text
exports/merged-csv-时间戳.xlsx
```

## 仍然可能有的限制

这个方案是浏览器自动化抓页面，不是官方 API。只要页面没有把某些字段渲染到订单列表里，脚本就无法凭空拿到那些字段。等开发 API 拿到后，可以把导出逻辑换成接口拉取，稳定性和字段完整性都会更好。
