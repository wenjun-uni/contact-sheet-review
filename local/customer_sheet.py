"""Local Excel import/export for WeChat contact review. No I/O outside the selected files."""

from __future__ import annotations

import io
import os
import re
import tempfile
import unicodedata
import zipfile
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


def _text(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _norm(value):
    return unicodedata.normalize("NFKC", _text(value)).strip()


def _key(value):
    return re.sub(r"[\s_./:（）()【】\[\]*\-]+", "", _norm(value).casefold())


_ALIASES = {
    "company": "公司名称|公司|公司名|企业名称|企业|单位名称|单位|客户公司|公司全称|客户名称|company|company name|organization",
    "name": "联系人|姓名|联系姓名|联系人姓名|客户姓名|客户联系人|联系人名字|人名|昵称|联系人名称|联系人昵称|name|contact|contact name|nickname",
    "wechat": "微信号|客户微信号|微信|微信账号|微信帐号|微信ID|微信号码|微信号必填|wechat|wechat id|weixin|weixin id|wx|wxid|wx号",
    "phone": "手机号|手机|联系手机|联系人手机|手机号码|客户手机号|联系电话|电话|电话号码|联系方式|移动电话|mobile|phone|mobile number|phone number|tel",
    "region": "地区|区域|所在地区|省市|城市|地域|所在地|客户地区|region|city|area",
    "industry": "行业|行业分类|所属行业|客户行业|industry|sector",
    "need": "客户需求|需求|需求内容|需求描述|需求信息|业务需求|need|needs|requirements|demand",
    "level": "客户等级|等级|客户分级|分级|评级|客户级别|意向等级|level|tier|grade",
    "greeting": "打招呼语|打招呼|打招呼内容|好友验证语|申请语|好友申请语|微信验证语|验证语|验证消息|申请消息|招呼语|问候语|好友申请消息|request message|friending msg|greeting",
    "consent": "授权联系|联系授权|授权状态|已授权|是否授权|是否同意联系|允许联系|已授权联系|是否允许联系|同意联系|授权|授权确认|consent|authorized|opt in",
    "blocked": "禁止联系|勿扰|请勿联系|勿打扰|拒绝联系|不联系|已退订|opt out|do not contact|dnc",
    "status": "状态|好友状态|申请状态|微信状态|添加状态|微信好友状态|联系状态|status|friend status",
}
_LOOKUP = {_key(s): k for k, names in _ALIASES.items() for s in names.split("|")}
_YES = {
    "是",
    "允许",
    "同意",
    "已授权",
    "已授权联系",
    "已同意",
    "允许联系",
    "同意联系",
    "yes",
    "true",
    "1",
    "y",
}
_NO = {
    "否",
    "未授权",
    "拒绝",
    "已拒绝",
    "已撤销",
    "已退订",
    "不同意",
    "不允许",
    "拒绝联系",
    "不允许联系",
    "不要联系",
    "禁止联系",
    "勿打扰",
    "勿扰",
    "请勿联系",
    "不联系",
    "no",
    "false",
    "0",
    "n",
    "optout",
    "donotcontact",
    "dnc",
}
_STATE = {
    "待添加": "待添加|未添加|待申请|pending|new",
    "已申请": "已申请|已发送|已提交|申请已发送|已发送申请|等待验证|等待通过|待通过|requested|submitted|sent",
    "已通过": "已通过|已添加|已是好友|已为好友|已加好友|好友|添加成功|friend|already friend|accepted|approved",
    "禁止联系": "禁止联系|拒绝|已拒绝|不联系|不要联系|请勿联系|勿扰|勿打扰|已退订|已撤销|拒绝联系|do not contact|blocked",
    "搜索不到": "搜索不到|搜索无结果|查无此人|未找到|搜不到|找不到|不存在|not found",
    "异常": "异常|失败|出错|error|failed",
    "待核对": "待核对|待确认|待核实|重复|duplicate|unknown",
}
_STATES = {_key(s): k for k, names in _STATE.items() for s in names.split("|")}
_LIMIT_COLS, _LIMIT_ROWS = 256, 20000


def _workbook(path):
    file = Path(path).expanduser()
    if file.suffix.lower() != ".xlsx" or not file.is_file():
        raise ValueError("请选择现有的 .xlsx 工作簿")
    with file.open("rb") as source:
        raw = source.read((16 << 20) + 1)
    if len(raw) > 16 << 20:
        raise ValueError("工作簿超过 16 MiB，请拆分后导入")
    data = io.BytesIO(raw)
    try:
        with zipfile.ZipFile(data) as archive:
            parts = archive.infolist()
            if len(parts) > 2048 or sum(p.file_size for p in parts) > 64 << 20:
                raise ValueError("工作簿解压体积或文件数过大")
            for part in parts:
                key = part.filename.lower()
                if part.flag_bits & 1 or key.endswith("vbaproject.bin"):
                    raise ValueError("不支持含宏或加密的工作簿")
                if key.endswith((".xml", ".rels")):
                    body = archive.read(part).replace(b"\x00", b"").lower()
                    if b"<!doctype" in body or b"<!entity" in body:
                        raise ValueError("工作簿含有不受支持的 XML 声明")
        data.seek(0)
        return load_workbook(data, read_only=True, data_only=False, keep_links=False)
    except (KeyError, zipfile.BadZipFile) as exc:
        raise ValueError("工作簿格式不正确，请重新另存为 .xlsx") from exc


def _headers(ws):
    if (ws.max_row or 0) > _LIMIT_ROWS or (ws.max_column or 0) > _LIMIT_COLS:
        raise ValueError(f"工作表超出 {_LIMIT_ROWS} 行或 {_LIMIT_COLS} 列，请先拆分")
    single = None
    for line, cells in enumerate(ws.iter_rows(max_row=30, values_only=True), 1):
        headers = [_text(v).strip() for v in cells]
        keys = [_LOOKUP.get(_key(v)) for v in headers]
        if not ({"wechat", "phone"} & set(keys)):
            continue
        repeated = {k for k, n in Counter(keys).items() if k and n > 1}
        if repeated:
            raise ValueError(
                f"第 {line} 行存在重复含义的列（{'、'.join(sorted(repeated))}），请明确区分"
            )
        mapping = {key: i for i, key in enumerate(keys) if key}
        if len(mapping) > 1:
            return line, headers, mapping
        # A title in a merged cell may use the same word as an ID header.
        if single is None:
            single = line, headers, mapping
    return single


def _phone(text):
    value = re.sub(r"[\s\-()]", "", _norm(text))
    return re.sub(r"^(?:\+?86|0086)(?=1[0-9]{10}$)", "", value)


def _draft(r):
    name, company = r["name"], r["company"]
    topic = r["need"] or r["industry"]
    address = f"{name}您好，" if name else "您好，"
    if company and topic and len(company) + len(topic) + len(name) <= 33:
        return f"{address}想和您聊聊{company}的{topic}，方便加个微信吗？"
    if topic and len(topic) + len(name) <= 33:
        return f"{address}想和您交流一下{topic}，方便加个微信吗？"
    if company:
        return f"{address}想了解一下{company}的需求，方便加个微信吗？"
    return f"{address}方便加个微信进一步沟通吗？"


def _parse(cells, sheet, row, headers, mapping):
    if len(cells) > _LIMIT_COLS:
        raise ValueError("列数过多，请先拆分工作表")
    raw = [_text(c.value) for c in cells]
    if not any(v.strip() for v in raw):
        return None
    # Preserve strings, including formulas, solely as inert audit data.
    original = [
        [
            headers[i]
            if i < len(headers) and headers[i]
            else f"列{get_column_letter(i + 1)}",
            v,
        ]
        for i, v in enumerate(raw)
    ]
    # On reimport, retain the first input's fields without nesting earlier exports.
    if (
        headers[: len(_FIELDS)] == [h for _, h, _ in _FIELDS]
        and len(headers) > len(_FIELDS)
        and all(h.startswith("原表｜") for h in headers[len(_FIELDS) :])
    ):
        original = [[h.removeprefix("原表｜"), v] for h, v in original[len(_FIELDS) :]]
    values = {k: "" for k in _ALIASES}
    issues = []
    for key, i in mapping.items():
        if i >= len(cells):
            continue
        if cells[i].data_type in {"f", "e"}:
            issues.append(f"{get_column_letter(i + 1)} 列含公式或错误值")
        else:
            values[key] = raw[i].strip()
    consent = _norm(values.pop("consent")).casefold()
    blocked = _norm(values.pop("blocked")).casefold()
    status = _key(values.pop("status"))
    state = _STATES.get(status, "待核对") if status else "待添加"
    if status and status not in _STATES:
        issues.append("原状态未识别")
    denied = (
        consent in _NO
        or blocked in _YES
        or blocked
        in {"禁止联系", "拒绝联系", "勿扰", "勿打扰", "请勿联系", "已退订", "禁止"}
        or state == "禁止联系"
    )
    if blocked and blocked not in {"0", "否", "false", "no", "n"} and not denied:
        issues.append("请核对勿扰标记")
        consent = ""
    wx, phone = values["wechat"], _phone(values["phone"])
    if not (wx or phone):
        issues.append("缺少微信号和手机号")
    if wx and not re.fullmatch(r"[A-Za-z0-9_-]{1,64}", wx):
        issues.append("微信号格式待核对")
    if phone and not re.fullmatch(r"(?:1[3-9][0-9]{9}|\+[1-9][0-9]{6,14})", phone):
        issues.append("手机号格式待核对")
    remark = "·".join(filter(None, (values["company"], values["name"])))
    if not remark:
        issues.append("缺少公司和联系人")
    greeting = values["greeting"] or _draft(values)
    if any(x in greeting + remark for x in ("\n", "\t", "\r")):
        issues.append("验证语或备注含换行或制表符")
    if issues and state not in {"已申请", "已通过", "待核对", "禁止联系"}:
        state = "异常"
    if denied:
        state = "禁止联系"
    return dict(
        values,
        phone=phone,
        row=row,
        sheet=sheet,
        remark=remark,
        greeting=greeting,
        consent="no"
        if denied
        else ("yes" if consent in _YES and not issues else "unknown"),
        status=state,
        reason="，".join(issues),
        duplicate_of=None,
        original=original,
    )


def _dedupe(rows):
    # Union by either ID. A bridge row can link two already-seen groups.
    parents = list(range(len(rows)))

    def root(i):
        while i != parents[i]:
            parents[i] = parents[parents[i]]
            i = parents[i]
        return i

    seen = {}
    for i, r in enumerate(rows):
        for key in ("wechat", "phone"):
            val = r[key].casefold()
            if val:
                j = seen.setdefault((key, val), i)
                parents[root(i)] = root(j)
    groups = defaultdict(list)
    for i, r in enumerate(rows):
        groups[root(i)].append(r)
    for group in groups.values():
        if len(group) < 2:
            continue
        first = group[0]
        states = {r["status"] for r in group}
        conflicts = any(
            len({r[k].casefold() for r in group if r[k]}) > 1
            for k in ("wechat", "phone", "name", "company")
        )
        priority = next(
            (s for s in ("禁止联系", "已通过", "已申请", "搜索不到") if s in states), ""
        )
        if priority:
            first["status"] = priority
        elif conflicts or states & {"异常", "待核对"}:
            first["status"] = "待核对"
        if priority == "禁止联系":
            for r in group:
                r["consent"] = "no"
        elif conflicts:
            for r in group:
                r["consent"] = "unknown"
        note = "重复组信息不一致，请人工核对" if conflicts else "同组重复已拦截"
        first["reason"] = "，".join(filter(None, [first["reason"], note]))
        for r in group[1:]:
            prev = r["status"]
            r["duplicate_of"] = first["row"]
            r["status"] = "重复"
            r["reason"] = "，".join(
                filter(
                    None,
                    [r["reason"], f"与第 {first['row']} 行重复", f"导入状态为{prev}"],
                )
            )


def load_rows(path: str, sheet: str = "") -> list[dict]:
    """Return data records in source order. All row numbers are 1-based Excel row numbers."""
    wb = _workbook(path)
    try:
        sheets = (
            [s for s in wb.worksheets if s.title == sheet]
            if sheet
            else [s for s in wb.worksheets if s.sheet_state == "visible"]
        )
        if not sheets:
            raise ValueError("未找到指定工作表或可见工作表")
        options = [(s, head) for s in sheets if (head := _headers(s)) is not None]
        if not options:
            raise ValueError("前 30 行未识别微信号或手机号表头")
        if len(options) > 1:
            raise ValueError("多个工作表存在联系人，请指定工作表名")
        ws, (line, headers, mapping) = options[0]
        rows = []
        for number, cells in enumerate(ws.iter_rows(min_row=line + 1), line + 1):
            if number > _LIMIT_ROWS:
                raise ValueError("行数过多，请先拆分工作表")
            record = _parse(cells, ws.title, number, headers, mapping)
            if record is not None:
                rows.append(record)
        if not rows:
            raise ValueError("表头下没有客户数据")
        _dedupe(rows)
        return rows
    finally:
        wb.close()


_FIELDS = [
    ("sheet", "来源工作表", 17),
    ("row", "原始行号", 12),
    ("company", "公司名称", 27),
    ("name", "联系人", 15),
    ("wechat", "微信号", 21),
    ("phone", "手机号", 19),
    ("region", "地区", 15),
    ("industry", "行业", 17),
    ("need", "客户需求", 26),
    ("level", "客户等级", 12),
    ("remark", "微信备注", 32),
    ("greeting", "好友验证语", 52),
    ("consent", "授权联系", 13),
    ("status", "状态", 13),
    ("reason", "原因", 35),
    ("duplicate_of", "重复源行", 13),
    ("updated_at", "操作时间", 29),
    ("result", "操作结果", 34),
]


def export_rows(rows: list[dict], path: str) -> None:
    """Save a new, non-executable workbook. Never overwrite the source or any existing file."""
    if not rows:
        raise ValueError("没有可导出的客户数据")
    target = Path(path).expanduser()
    if target.suffix.lower() != ".xlsx":
        raise ValueError("导出文件须以 .xlsx 结尾")
    if target.exists() or target.is_symlink():
        raise FileExistsError("请另选新文件名，原文件已保留")
    wb = Workbook()
    ws = wb.active
    ws.title = "客户管理"
    ws.freeze_panes = "E2"
    ws.sheet_view.showGridLines = False

    def put(line, col, value):
        cell = ws.cell(line, col, value)
        if isinstance(value, str):
            # Explicitly store formulas and Excel error literals as plain text.
            cell.data_type = "s"
        return cell

    raw_count = max(len(r.get("original", [])) for r in rows)
    longest = max(rows, key=lambda r: len(r.get("original", []))).get("original", [])
    fields = _FIELDS + [(None, "原表｜" + k, 22) for k, _ in longest]
    for idx, (_, title, width) in enumerate(fields, 1):
        h = put(1, idx, title)
        h.font = Font(name="PingFang SC", size=11, bold=True, color="FFFFFF")
        h.fill = PatternFill(
            "solid", fgColor="1F5068" if idx <= len(_FIELDS) else "53687A"
        )
        h.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.row_dimensions[1].height = 26
    colors = {
        "已通过": "D7F3E6",
        "已申请": "DDEBFD",
        "异常": "FCE5E5",
        "待核对": "FFF0D1",
        "重复": "E6EDF3",
        "禁止联系": "FCE5E5",
        "搜索不到": "FFF0D1",
    }
    normal = Alignment(vertical="center", wrap_text=True)
    for line, r in enumerate(rows, 2):
        for col, (key, _, _) in enumerate(_FIELDS, 1):
            val = r.get(key, "")
            if key == "consent":
                val = {"yes": "是", "no": "否", "unknown": "未确认"}.get(val, "未确认")
            c = put(line, col, val)
            c.alignment = normal
            if key == "status" and val in colors:
                c.fill = PatternFill("solid", fgColor=colors[val])
        for col, (_, v) in enumerate(r.get("original", []), len(_FIELDS) + 1):
            put(line, col, v)
        ws.row_dimensions[line].height = 36
    ws.auto_filter.ref = (
        f"A1:{get_column_letter(len(_FIELDS) + raw_count)}{len(rows) + 1}"
    )
    # Publish a complete, private file atomically. Hard-link creation fails if target exists.
    with tempfile.NamedTemporaryFile(dir=target.parent, suffix=".xlsx") as temp:
        wb.save(temp)
        temp.flush()
        os.fsync(temp.fileno())
        os.link(temp.name, target)
    wb.close()
