# 联系人表格核对工具

![Contact Sheet Review](showcase/cover.svg)

[English](README.en.md) · [架构、开发与路线图](DEVELOPMENT.md) · [自动测试](https://github.com/wenjun-uni/contact-sheet-review/actions/workflows/checks.yml) · [发布版本](https://github.com/wenjun-uni/contact-sheet-review/releases)

在本地检查 Excel 中的重复联系人、授权冲突和资料缺失。公开版从 WeChatMCP 本地扩展抽取表格读写部分，无需登录微信、连接 MCP 或提供密钥。工具不会发起好友请求或发送消息。

## 安装

下载源码并进入根目录，在 macOS 或 Linux 上使用 Python 3.10 以上版本。

```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python -m unittest discover -s tests -v
```

## 核对自己的表格

准备一份 `contacts.xlsx`，表头至少包含“微信号”或“手机号”。可以再加上“公司名称”“联系人”“授权联系”“禁止联系”“状态”等列。使用下面的虚构示例即可试验去重。

| 微信号 | 联系人 | 授权联系 | 禁止联系 |
| --- | --- | --- | --- |
| demo_example_1 | 样例甲 | 是 | 否 |
| DEMO_EXAMPLE_1 | 样例甲 | 否 | 是 |

```sh
python review.py contacts.xlsx
python review.py contacts.xlsx --out checked.xlsx
```

第一条命令只显示汇总。第二条生成新文件，保留原字段、原始行号、备注和核对结果。多张表包含联系人时，用 `--sheet 表名` 指定。导出文件含原始资料，需在本地妥善保管。

## 范围与验证

相同微信号或手机号会合并为重复组，拒绝联系优先。手机号或账号相同并不保证是同一人，需要人工复核。仅处理未加密的 XLSX，文件大小不超过 16 MiB，单表最多 20,000 行、256 列。导出需要支持硬链接的文件系统，不会覆盖已有文件。

5 项离线测试覆盖 100 和 1,000 行合成样本、传递去重、授权冲突、历史状态、公式转文本和覆盖保护。

本仓库仅含本地表格模块、测试与命令行入口。原安装包所用 [上游项目](https://github.com/zbvxbb622-code/wechat-mcp-friend-automation) 对应版本为 `5aae411`，保留 [原 MIT 许可](LICENSE)。

## 相关项目

[WeChat Follow-up](https://github.com/wenjun-uni/wechat-followup) · [Order Checkup](https://github.com/wenjun-uni/order-checkup) · [作品目录](https://github.com/wenjun-uni/wenjun-uni)

## 许可范围

本项目的原创代码采用 [MIT 许可](LICENSE)。上游代码、第三方数据、素材和商标分别遵循原有条款。此授权不涵盖上游应用本身。
