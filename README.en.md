# Contact sheet review · Local Excel audit

![Contact Sheet Review](showcase/cover.svg)

[简体中文](README.md) · [Architecture & roadmap · 中文](DEVELOPMENT.md) · [Checks](https://github.com/wenjun-uni/contact-sheet-review/actions/workflows/checks.yml) · [Releases](https://github.com/wenjun-uni/contact-sheet-review/releases)

Find duplicate contacts, missing fields and conflicting permission records in an Excel workbook. This extracted module runs locally without WeChat, an MCP server or credentials. It does not send messages or requests.

## Install and test

Use Python 3.10 or later on macOS or Linux.

```sh
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python -m unittest discover -s tests -v
```

## Check a workbook

Create `contacts.xlsx` with a WeChat ID column **微信号** or a phone column **手机号**. Try these fictional rows to check case normalization and a permission conflict.

| 微信号 | 联系人 | 授权联系 | 禁止联系 |
| --- | --- | --- | --- |
| demo_example_1 | Sample A | 是 | 否 |
| DEMO_EXAMPLE_1 | Sample A | 否 | 是 |

```sh
python review.py contacts.xlsx
python review.py contacts.xlsx --out checked.xlsx
```

The first command prints a summary. The second writes a new workbook. Select a worksheet with `--sheet "Sheet name"`. A do-not-contact flag takes priority. A shared phone number or ID is only evidence for manual review.

Use unencrypted XLSX files up to 16 MiB and sheets up to 20,000 rows and 256 columns. Export requires a filesystem supporting hard links. Existing files are protected from overwrite. Exports retain source details and must stay private.

Based on the local spreadsheet module used with [the upstream project](https://github.com/zbvxbb622-code/wechat-mcp-friend-automation) at `5aae411`. See the [original MIT license](LICENSE).

## Related projects

[WeChat Follow-up](https://github.com/wenjun-uni/wechat-followup) · [Order Checkup](https://github.com/wenjun-uni/order-checkup) · [All projects](https://github.com/wenjun-uni/wenjun-uni)

## License

[MIT](LICENSE) applies to the original code contributed here. Upstream code, third-party data, assets and trademarks retain their own terms. This does not grant rights over the upstream application.
