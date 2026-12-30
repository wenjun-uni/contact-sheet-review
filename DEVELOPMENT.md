# 联系人表格核对工具 · 开发指南

[使用说明](README.md) · [English](README.en.md)

## 运行路径

```mermaid
flowchart TD
    A["未加密 XLSX"] --> B["工作表与表头检查"] --> C["字段规范化"] --> D["关联重复组"]
    D --> E["授权冲突与备注"]
    E --> F["命令行汇总"]
    E --> G["新工作簿"]
```

`review.py` 提供命令行入口，`local/customer_sheet.py` 负责读取与导出。`_dedupe` 处理不同标识之间的传递关联，重复组需要人工复核。导出保留原始行号与记录，必须按原数据的敏感程度管理。

## 怎样验证改动

1. 在虚拟环境安装 `requirements.txt`，执行 `python -m unittest discover -s tests -v`。关注重复组、冲突、公式转文本和防覆盖用例。
2. 用 README 的两行虚构表格执行 `python review.py contacts.xlsx`，检查大小写变化仍能识别同一标识，禁止联系优先。
3. 执行 `python review.py contacts.xlsx --out checked.xlsx`，再次指定同一目标文件，应拒绝覆盖。只在支持硬链接的测试文件系统上验收导出。

## 后续计划

- 增加只列出重复原因和行号的精简导出选项。
- 为多工作表文件提供表头识别结果预览。
