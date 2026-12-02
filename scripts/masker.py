# -*- coding: utf-8 -*-
"""
本地数据脱敏引擎 —— 纯本地规则处理，不联网、不经过任何大模型。

规则思路：
- 列名永远不改，只改列内的值
- 根据列名关键词自动识别字段类型，套用对应的脱敏规则
- 同一列内相同的值映射成相同的结果（如公司名 -> 简称保持一致）
- 未选中的列原样保留
"""
import csv
import io
import random
import re
from datetime import date as _date, datetime, timedelta
from pathlib import Path

import openpyxl
import xlrd

# 工作表名里含这些词 -> 判定为敏感工作表（需弹提醒确认是否整表加密）
SENSITIVE_SHEET_KEYWORDS = [
    "密码", "口令", "密钥", "秘钥", "账号", "帐号", "password", "pwd", "passwd", "token", "secret",
]


def is_sensitive_sheet(name) -> bool:
    """检测工作表名是否含密码/账号等敏感字眼。"""
    text = str(name).lower()
    return any(kw in text for kw in SENSITIVE_SHEET_KEYWORDS)


# ---------------------------------------------------------------------------
# 列名关键词 -> 字段类型
# ---------------------------------------------------------------------------
TYPE_KEYWORDS = {
    "date":    ["日期", "时间", "期限", "生日", "出生", "入职", "到期", "过期", "创建", "更新",
                "date", "time", "deadline", "birthday"],
    "secret":  ["密码", "口令", "密钥", "秘钥", "凭据", "password", "pwd", "passwd", "token", "secret"],
    "money":   ["金额", "费用", "价格", "单价", "总价", "总额", "合计", "工资", "薪资",
                "收入", "成本", "预算", "报价", "欠款", "回款", "提成", "奖金", "罚款",
                "报销", "发票", "货款", "定金", "尾款", "折扣", "amount", "price"],
    "company": ["公司", "客户", "供应商", "单位", "企业", "甲方", "乙方", "厂商",
                "合作方", "经销商", "代理商", "门店", "商户", "vendor", "client"],
    "phone":   ["手机", "电话", "联系方式", "号码", "mobile", "phone", "tel"],
    "person":  ["姓名", "联系人", "负责人", "经办人", "对接人", "员工", "经理", "业主", "applicant", "name"],
    "idcard":  ["身份证", "证件号", "护照", "idcard", "id_card"],
    "email":   ["邮箱", "邮件", "email", "mail"],
    "bank":    ["银行卡", "卡号", "账号", "账户", "bank", "account"],
    "address": ["地址", "住址", "通讯地址", "address"],
}

# 「按列名自动」时每种类型实际套用的规则
AUTO_RULE_MAP = {
    "secret": "xxx",      # 密码/密钥 -> 直接替换成 xxx（不留任何痕迹）
    "date": "date_year",   # 日期 -> 只保留年份（如 2024-03-15 -> 2024），仍可读
    "money": "prob",      # 金额 -> 随机概率数
    "company": "company", # 公司名 -> 简称
    "phone": "phone",
    "person": "person",
    "idcard": "idcard",
    "email": "email",
    "bank": "bank",
    "address": "generic",
    "other": "xxx",
}

# 公司名简称处理时要剥掉的后缀词（按长短优先匹配）
COMPANY_SUFFIXES = [
    "股份有限公司", "有限责任公司", "有限公司", "分公司", "集团公司", "集团",
    "股份", "控股", "科技", "技术", "数字", "信息", "网络", "贸易", "实业",
    "电子", "软件", "传媒", "文化", "咨询", "服务", "工程", "建设", "置业",
    "地产", "物流", "供应链", "有限", "责任",
]


def guess_type(column_name: str) -> str:
    """根据列名猜测字段类型，匹配不上返回 other。"""
    name = str(column_name).lower()
    for ctype, keywords in TYPE_KEYWORDS.items():
        for kw in keywords:
            if kw in name:
                return ctype
    return "other"


# ---------------------------------------------------------------------------
# 各类型脱敏实现
# ---------------------------------------------------------------------------
def _mask_xxx(value):
    """直接替换成 xxx。"""
    return "xxx"


def _mask_prob(value):
    """替换成 0~1 之间的随机概率数（两位小数）。"""
    return round(random.uniform(0.05, 0.95), 2)


def _mask_company(value, cache=None):
    """公司名 -> 简称。同一列内同一个名字映射到同一个简称。"""
    text = str(value).strip()
    if not text or text in ("xxx",):
        return value
    if cache is not None and text in cache:
        return cache[text]

    short = text
    # 去掉地名开头的行政区划词（如 深圳/上海市/杭州市），只去一次前缀
    short = re.sub(r"^[\u4e00-\u9fa5]{2,3}[省市自治区]", "", short)
    # 剥掉常见企业后缀词
    changed = True
    while changed and short:
        changed = False
        for suf in COMPANY_SUFFIXES:
            if short.endswith(suf) and len(short) > len(suf):
                short = short[: -len(suf)]
                changed = True
                break
    # 去掉英文/括号残留
    short = re.sub(r"[（(].*?[)）]", "", short).strip()
    if not short:
        short = text[:2]
    if len(short) > 4:
        short = short[:4]

    if cache is not None:
        cache[text] = short
    return short


def _mask_phone(value):
    """手机号 -> 138****5678。非 11 位手机号则通用打码。"""
    digits = re.sub(r"\D", "", str(value))
    if len(digits) == 11 and digits.startswith("1"):
        return digits[:3] + "****" + digits[7:]
    return _mask_generic(value)


def _mask_person(value):
    """姓名 -> 张* / 张*明（保留姓氏，后面打码）。"""
    text = str(value).strip()
    if len(text) <= 1:
        return value
    return text[0] + "*" * (len(text) - 1)


def _mask_idcard(value):
    """身份证 -> 前 6 后 4，中间打码。"""
    text = str(value).strip()
    if len(text) >= 11:
        return text[:6] + "*" * (len(text) - 10) + text[-4:]
    return _mask_generic(value)


def _mask_email(value):
    """邮箱 -> a***@domain.com。"""
    text = str(value).strip()
    if "@" in text:
        local, _, domain = text.partition("@")
        head = local[0] if local else "*"
        return head + "***@" + domain
    return _mask_generic(value)


def _mask_bank(value):
    """卡号/账号 -> 前 4 后 4，中间打码。"""
    text = str(value).strip()
    if len(text) >= 9:
        return text[:4] + "*" * (len(text) - 8) + text[-4:]
    return _mask_generic(value)


def _mask_generic(value):
    """通用打码：保留前 1/3 字符，其余替换成 *。"""
    text = str(value).strip()
    keep = max(1, len(text) // 3)
    return text[:keep] + "*" * (len(text) - keep)


def _mask_date(value, mode="year"):
    """
    日期脱敏：从原始日期里解析出年月日，再按 mode 输出，保证仍然可读。
    - year:  只保留年份，如 2024-03-15 -> 2024
    - month: 只保留到月，如 2024-03-15 -> 2024-03
    - shift: 日期整体平移固定天数，保持 yyyy-mm-dd 可读（同一原日期偏移一致）
    """
    text = str(value).strip()
    m = re.search(r"(\d{4})[-/年.](\d{1,2})(?:[-/月.](\d{1,2}))?", text)
    if not m:
        return _mask_generic(value)
    year, month = int(m.group(1)), int(m.group(2))
    day = int(m.group(3)) if m.group(3) else 1
    if mode == "year":
        return str(year)
    if mode == "month":
        return f"{year}-{month:02d}"
    if mode == "shift":
        try:
            import hashlib
            # 用原值哈希派生固定偏移，保证同列相同日期脱敏后仍然相同
            offset = int.from_bytes(hashlib.md5(text.encode()).digest()[:4], "big") % 181 - 90
            shifted = _date(year, month, day) + timedelta(days=offset)
            return shifted.strftime("%Y-%m-%d")
        except (ValueError, OverflowError):
            return f"{year}-{month:02d}"
    return str(year)


def _mask_date_year(value):
    return _mask_date(value, "year")


def _mask_date_month(value):
    return _mask_date(value, "month")


def _mask_date_shift(value):
    return _mask_date(value, "shift")


RULES = {
    "xxx": _mask_xxx,
    "prob": _mask_prob,
    "company": _mask_company,
    "phone": _mask_phone,
    "person": _mask_person,
    "idcard": _mask_idcard,
    "email": _mask_email,
    "bank": _mask_bank,
    "generic": _mask_generic,
    "date_year": _mask_date_year,
    "date_month": _mask_date_month,
    "date_shift": _mask_date_shift,
}


def mask_value(value, rule: str, cache: dict | None = None):
    """按指定规则脱敏单个值。空值原样返回。"""
    if value is None:
        return value
    if isinstance(value, float) and value != value:  # NaN
        return value
    text = str(value).strip()
    if text == "":
        return value
    func = RULES.get(rule)
    if func is None:
        return value
    if rule == "company":
        return _mask_company(value, cache=cache)
    return func(value)


# ---------------------------------------------------------------------------
# 文件读取（列名原样保留）
# ---------------------------------------------------------------------------
def read_workbook(path: Path):
    """读取 xlsx/xls/csv，返回 [(sheet名, [列名], [行数据dict列表])]。"""
    suffix = path.suffix.lower()
    if suffix == ".csv":
        for enc in ("utf-8-sig", "gbk", "utf-8"):
            try:
                with open(path, "r", encoding=enc, newline="") as f:
                    rows = list(csv.reader(f))
                break
            except UnicodeDecodeError:
                continue
        else:
            raise ValueError("无法识别 CSV 文件编码")
        if not rows:
            raise ValueError("CSV 文件为空")
        header, data = rows[0], rows[1:]
        return [("Sheet1", header, [dict(zip(header, r)) for r in data])]

    if suffix == ".xlsx":
        wb = openpyxl.load_workbook(path, data_only=True)
        sheets = []
        for ws in wb.worksheets:
            rows = [[("" if c is None else c) for c in row] for row in ws.iter_rows(values_only=True)]
            while rows and all(str(c).strip() == "" for c in rows[-1]):
                rows.pop()
            if not rows:
                # 空工作表也保留，保证输出与原表结构一致
                sheets.append((ws.title, [], []))
                continue
            first = rows[0]
            if all(str(c).strip() == "" for c in first):
                # 没有表头（第一行全空）：用占位列名保住所有列的数据，写出时还原为空
                max_cols = max(len(r) for r in rows)
                header = [f"__col{i}__" for i in range(max_cols)]
                data = [dict(zip(header, list(r) + [""] * (max_cols - len(r)))) for r in rows]
            else:
                header, data = list(first), [dict(zip(first, r)) for r in rows[1:]]
            sheets.append((ws.title, header, data))
        return sheets

    if suffix == ".xls":
        wb = xlrd.open_workbook(str(path))
        sheets = []
        for ws in wb.sheets():
            if ws.nrows == 0:
                continue
            header = [("" if c is None else str(c)) for c in ws.row_values(0)]
            data = [dict(zip(header, ws.row_values(i))) for i in range(1, ws.nrows)]
            sheets.append((ws.name, header, data))
        return sheets

    raise ValueError(f"不支持的文件格式: {suffix}")


def write_workbook(path: Path, sheets, column_rules, whole_sheets=None):
    """
    按规则写出脱敏后的文件。
    column_rules: {(sheet名, 列名): rule}
    whole_sheets: 需要整表加密的工作表名集合（整表所有非空单元格 -> xxx）
    """
    suffix = path.suffix.lower()
    whole_sheets = set(whole_sheets or [])

    def masked_sheets():
        out = []
        for sheet_name, header, rows in sheets:
            # 整表加密：该工作表所有非空单元格统一替换成 xxx（不论列名）
            if sheet_name in whole_sheets:
                new_rows = []
                for row in rows:
                    new_rows.append({col: ("xxx" if v is not None and str(v).strip() != "" else v)
                                     for col, v in row.items()})
                out.append((sheet_name, header, new_rows))
                continue
            # 每列一个映射缓存，保证公司名等映射一致
            caches = {col: {} for col in header}
            new_rows = []
            for row in rows:
                new_row = {}
                for col in header:
                    v = row.get(col)
                    rule = column_rules.get((sheet_name, col))
                    if rule and rule != "keep":
                        new_row[col] = mask_value(v, rule, caches[col])
                    else:
                        new_row[col] = v
                new_rows.append(new_row)
            out.append((sheet_name, header, new_rows))
        return out

    if suffix == ".csv":
        sheet_name, header, rows = masked_sheets()[0]
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(header)
            for row in rows:
                writer.writerow([row.get(c, "") for c in header])
        return

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sheet_name, header, rows in masked_sheets():
        ws = wb.create_sheet(title=str(sheet_name)[:31] or "Sheet")
        # 占位列名（原表无表头）写回空字符串，保持与原表一致
        display_header = ["" if re.fullmatch(r"__col\d+__", str(h)) else ("" if h == "" else str(h))
                          for h in header]
        if display_header:
            ws.append(display_header)
        for row in rows:
            ws.append([row.get(h, "") for h in header])
    wb.save(path)
