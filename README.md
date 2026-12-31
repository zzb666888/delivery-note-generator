# delivery-note-generator 钢结构送货单生成器

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![GitHub stars](https://img.shields.io/github/stars/zzb666888/delivery-note-generator?style=social)](https://github.com/zzb666888/delivery-note-generator/stargazers)
[![GitHub issues](https://img.shields.io/github/issues/zzb666888/delivery-note-generator)](https://github.com/zzb666888/delivery-note-generator/issues)

单文件 Python 工具，按 JSON 配置生成钢结构送货单 / 发货单 Excel（.xlsx）。

## 功能
- 固定 8 列（A–H）：序号 | 构件编号 | 构件名称 | 截面型材 | 长度(mm) | 材质 | 数量(件) | 备注
- 默认不显示任何重量列或重量字样，命中重量词会报错拦截；确需显示时加 `--allow-weight`
- 合计件数用动态公式 `=SUM(...)` 统计
- 宋体排版，A4 纵向单页、水平居中、对称页边距，适合直接打印

## 依赖
- Python 3，`openpyxl`（`pip install openpyxl`）

## 用法
```bash
# 生成示例配置模板（示例公司信息，请改成自己的）
python build_delivery_note.py --init-template sample_delivery.json

# 按配置生成送货单
python build_delivery_note.py --config delivery_data.json --out 钢结构产品送货单.xlsx
```

配置 JSON 字段见模板：供货/收货单位、电话、合同号、送货地址、项目内容、日期、车牌、驾驶员、备注，以及 `items` 构件明细数组。

## 许可证
MIT，见 LICENSE。


## 反馈与贡献
- 试用中遇到问题：欢迎提 Issue，请附输入示例、期望结果和实际结果（注意打码客户/项目信息）。
- 想要新功能：提 Issue 说明使用场景；有代码改进欢迎 PR。
- 如果这个工具帮到了你，欢迎 Star 让更多同行看到。
