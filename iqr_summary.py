#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""发票二维码工具 · 发票解析与汇总

从票据 PDF 提取字段（交款人 / 票据号码 / 开票日期 / 金额合计 / 各支付类），
并把整批票据汇总成 Excel（「统计（剔重后）」+「重复票据」两块，含公式缓存值注入）。

拆出来的目的：主程序专注界面与流程编排。pymupdf / openpyxl 仍是函数内懒加载，
import 本模块不会拖慢启动。PyInstaller 打包会沿 import 自动收集，spec 无需改动。
"""

import os
import re
from collections import Counter
# ⚠️ 必须是 `import datetime`（模块），不是 `from datetime import datetime`：
#    下面调用写的是 datetime.datetime.now()。拆模块时这行被写成了导入类，
#    结果汇总发票在生成文件名这一步直接 AttributeError 崩掉（v4.10.0 线上 bug）。
import datetime




# =====================================================================
# 发票汇总模块（来自“汇总票据”会话的 invoice_summary.py，集成到此工具）
# 针对江苏省医疗门诊收费票据 / 电子票据，提取关键字段并汇总到 Excel。
# =====================================================================

def _norm_colon(s: str) -> str:
    """把全角冒号统一成半角，便于匹配标签。"""
    return s.replace("：", ":")


class _Pages:
    """页词表的查询视图：每页「全角冒号规范化」后的文本按需生成、只做一次。

    parse_invoice 会按 8 个标签轮流查同一批页；若每次查询都现场规范化整页文本，
    同一页就要重复处理 8 遍。这里把结果缓存下来复用，而且**只在该页真的被查到
    时才生成** —— 靠前就能命中的字段不必为整页付代价。
    """

    __slots__ = ("_pages", "_norm")

    def __init__(self, pages_words):
        self._pages = list(pages_words)
        self._norm: list = [None] * len(self._pages)

    def __iter__(self):
        for i, words in enumerate(self._pages):
            norm = self._norm[i]
            if norm is None:
                norm = [_norm_colon(w["text"]) for w in words]
                self._norm[i] = norm
            yield words, norm


def _extract_field(words, label, gather_line=False, norm=None):
    """在单页 words 中查找包含 label 的词，返回其后的取值。

    ``norm`` 是该页 words 的规范化文本表（见 ``_Pages``）；传入可省掉重复规范化。
    """
    if norm is None:
        norm = [_norm_colon(w["text"]) for w in words]
    labeln = _norm_colon(label)
    for i, tn in enumerate(norm):
        idx = tn.find(labeln)
        if idx == -1:
            continue
        val = tn[idx + len(labeln):].strip()
        if gather_line:
            # 「同一行」= |Δtop| < 3 且位于该标签右侧，按 x0 从左到右拼接
            w = words[i]
            line_words = [x for x in words
                          if abs(x["top"] - w["top"]) < 3 and x["x0"] > w["x0"]]
            line_words.sort(key=lambda x: x["x0"])
            val = (val + "".join(x["text"] for x in line_words)).strip()
        return val
    return None


def _field_search(pages, candidates):
    """跨页查找字段。candidates: [(label, gather_line), ...]。

    ``pages`` 推荐传 ``_Pages(page.extract_words() 列表)``，让每页的文本规范化
    在整份 PDF 内只做一次；传普通 words 列表也兼容（会自动包装）。
    """
    if not isinstance(pages, _Pages):
        pages = _Pages(pages)
    for words, norm in pages:
        for label, gather in candidates:
            v = _extract_field(words, label, gather, norm=norm)
            if v:
                return v
    return None


def _normalize_date(s):
    if not s:
        return ""
    s = s.strip()
    m = re.search(r"(\d{4})年(\d{1,2})月(\d{1,2})日", s)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    m = re.search(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    return s


def _to_num(s):
    """把金额/统筹字符串转成 float（写入 Excel 后即为数字，可被 SUM 计算）。

    支持千位分隔符（英文逗号与中文逗号），例如 "1,234.56" / "1，234.56"
    会正确解析为 1234.56（之前遇到逗号会把金额截断，只识别到 "1"）。
    返回 float 或 None（缺失/无法解析时）。数字一律非负，便于求和统计。
    """
    if s is None:
        return None
    if isinstance(s, (int, float)):
        return float(s)
    txt = str(s).replace(",", "").replace("，", "")  # 去除千分位逗号（中英文）
    m = re.search(r"-?\d+(?:\.\d+)?", txt)
    if not m:
        return None
    try:
        return float(m.group(0))
    except ValueError:
        return None


# ---- 中文大写金额解析（小写解析失败时的兜底/校验）----
_CN_DIGITS = {
    "零": 0, "〇": 0, "一": 1, "壹": 1, "二": 2, "贰": 2, "两": 2,
    "三": 3, "叁": 3, "四": 4, "肆": 4, "五": 5, "伍": 5, "六": 6,
    "陆": 6, "七": 7, "柒": 7, "八": 8, "捌": 8, "九": 9, "玖": 9,
}


_CN_UNITS = {
    "十": 10, "拾": 10, "百": 100, "佰": 100, "千": 1000, "仟": 1000,
    "万": 10000, "萬": 10000, "亿": 100000000,
}


def _cn_section_to_num(s: str) -> int:
    """解析不含「万/亿」的中文数字段为整数。"""
    total = 0
    section = 0
    number = 0
    for ch in s:
        if ch in _CN_DIGITS:
            number = _CN_DIGITS[ch]
        elif ch in _CN_UNITS:
            unit = _CN_UNITS[ch]
            if unit >= 10000:
                section = (section + number) * unit
                total += section
                section = 0
                number = 0
            else:
                section += number * unit
                number = 0
    total += section + number
    return total


def _cn_capital_to_num(text):
    """把「金额合计（大写）」的中文大写金额解析为 float。
    仅用作小写金额解析失败时的兜底；无法解析返回 None。"""
    if not text:
        return None
    t = text.replace(" ", "").replace("整", "").replace("正", "")
    int_part = t
    dec_part = ""
    m = re.search(r"[元圆]", t)
    if m:
        int_part = t[:m.start()]
        dec_part = t[m.end():]
    dec_val = 0.0
    jiao = re.search(r"([零壹贰叁肆伍陆柒捌玖一二三四五六七八九])角", dec_part)
    if jiao:
        dec_val += _CN_DIGITS.get(jiao.group(1), 0) * 0.1
    fen = re.search(r"([零壹贰叁肆伍陆柒捌玖一二三四五六七八九])分", dec_part)
    if fen:
        dec_val += _CN_DIGITS.get(fen.group(1), 0) * 0.01
    if dec_val == 0.0 and dec_part:
        dm = re.search(r"\d+", dec_part)
        if dm:
            dec_val = float(dm.group(0)) / 100.0
    int_val = _cn_section_to_num(int_part)
    if int_val == 0 and dec_val == 0.0:
        return None
    return int_val + dec_val


# =====================================================================
# 住院信息解析（票据类型 / 住院号 / 住院日期区间）
#
# 票面原文（住院票）：``住院号：<数字>  住院科别：神经内科  住院时间：25-8-11至25-8-16``
# 门诊票则是 ``就诊日期：20250811 10:15:28``，**没有**住院号与住院时间。
# =====================================================================

TYPE_INPATIENT = "住院"
TYPE_OUTPATIENT = "门诊"
TYPE_UNKNOWN = "未知"

# 住院号必须是 4~20 位纯数字：文字层是可被 PDF 内容影响的输入，过短的"号"
# （如 1、12）极易是别的数字串误命中，拿来当去重键会**把两张无关的票判成重复票**
# 进而整张舍弃。宁可解析失败（该票不参与判重），也不能猜。
_RE_HOSP_NO = re.compile(r"(\d{4,20})")

# 日期区间：支持 25-8-11 / 2025-8-11 / 2025年8月11日 / 2025/8/11 / 2025.8.11
_RE_RANGE = re.compile(
    r"(\d{2,4})\s*[-年./]\s*(\d{1,2})\s*[-月./]\s*(\d{1,2})\s*日?"
    r"\s*(?:至|到|~|～|—|–|-)\s*"
    r"(\d{2,4})\s*[-年./]\s*(\d{1,2})\s*[-月./]\s*(\d{1,2})\s*日?")

# 紧凑 8 位：20250811至20250816
_RE_RANGE8 = re.compile(r"(?<!\d)(\d{8})\s*(?:至|到|~|～|—|–|-)\s*(\d{8})(?!\d)")


def _has_label(pages, label):
    """整份 PDF 是否出现某个标签（不看取值是否为空）。

    类型判定必须用「标签在不在」，不能用「取到值没有」：``住院号：`` 后面
    万一没印数字，取值是空，但票据类型依然是住院。
    """
    if not isinstance(pages, _Pages):
        pages = _Pages(pages)
    for _words, norm in pages:
        for tn in norm:
            if label in tn:
                return True
    return False


def _mk_date(y, m, d):
    """年份补全 + 合法性校验，失败返回 None。"""
    try:
        y, m, d = int(y), int(m), int(d)
    except (TypeError, ValueError):
        return None
    if y < 100:                      # 两位年份：25 → 2025
        y += 2000
    if not (2000 <= y <= datetime.date.today().year + 1):
        return None
    try:
        return datetime.date(y, m, d)
    except ValueError:               # 2 月 30 日之类
        return None


def _parse_hosp_ranges(text):
    """从「住院时间」取值里解析出全部区间，返回 ``[(date, date), ...]``（按开始日升序）。

    ⚠️ 只做**语法**解析，**不**丢弃 ``end < start`` 的区间 —— 那属于业务判定，
    交给调用方记日志，免得这里静默吞掉一条"看得见的原文"。
    """
    if not text:
        return []
    out = []
    for m in _RE_RANGE.finditer(text):
        a = _mk_date(*m.group(1, 2, 3))
        b = _mk_date(*m.group(4, 5, 6))
        if a and b:
            out.append((a, b))
    for m in _RE_RANGE8.finditer(text):
        a = _mk_date(m.group(1)[:4], m.group(1)[4:6], m.group(1)[6:])
        b = _mk_date(m.group(2)[:4], m.group(2)[4:6], m.group(2)[6:])
        if a and b and (a, b) not in out:
            out.append((a, b))
    out.sort(key=lambda x: (x[0], x[1]))
    return out


def _range_text(ranges):
    """区间 → 展示串：``YYYY-MM-DD ~ YYYY-MM-DD``，多个用「；」连接（不合并，保留事实）。"""
    return "；".join(f"{a.isoformat()} ~ {b.isoformat()}" for a, b in ranges)


def _scan_ranges_whole_page(pages):
    """跨行断字的兜底：在整页拼接文本里定位「住院时间」再往后 60 字找区间。

    ``_extract_field(gather_line=True)`` 只拼**同一 top 行**的词；票面若把
    ``25-8-11至25-8-`` 与 ``16`` 排成两行（换行断字），按行取就拿不全。
    """
    if not isinstance(pages, _Pages):
        pages = _Pages(pages)
    for _words, norm in pages:
        joined = "".join(norm)
        idx = joined.find("住院时间")
        if idx == -1:
            continue
        found = _parse_hosp_ranges(joined[idx: idx + 60])
        if found:
            return found
    return []


def _date_set(ranges):
    """把 ``[(start, end), ...]`` 展开成唯一日期集合。

    **左闭右开**：入院日计入、出院日不计入（方案 P1）。``date`` 对象本身按
    (年, 月, 日) 比较，天然忽略时分秒（方案 R1）。
    """
    s = set()
    for a, b in ranges:
        d = a
        while d < b:
            s.add(d)
            d = datetime.date.fromordinal(d.toordinal() + 1)
    return s


def _segments(dates):
    """连续段数：相邻两天算同一段，出现断档即新的一段。"""
    if not dates:
        return 0
    s = sorted(dates)
    n = 1
    for x, y in zip(s, s[1:]):
        if (y - x).days != 1:
            n += 1
    return n


def _load_pages_words(pdf_path):
    """取一份 PDF 的「每页词表」，元素为 ``{"text", "top", "x0", "x1"}`` 字典。

    结构与 ``pdfplumber.Page.extract_words()`` 的输出**保持一致**，因此下游的
    ``_Pages`` / ``_extract_field`` / ``_field_search`` 以及全部取值规则一行都不用改。

    为什么用 PyMuPDF（而不是 pdfplumber）：取词走 C 实现，实测快 4–12 倍
    （真实票据 15 份：122.8 → 14.7 ms/份，字段结果逐项一致）；
    而且 ``pymupdf`` 本就是转图功能的现有依赖，**零新增包**。

    ``page.get_text("words")`` 每个词是一个 8 元组
    ``(x0, y0, x1, y1, 词文本, block_no, line_no, word_no)``；
    这里只取下游真正用到的四个：词文本、``y0``（→ ``top``）、``x0``、``x1``。
    坐标单位与 pdfplumber 相同（均为 point），故「同一行」的 ``Δtop < 3`` 判据可原样沿用。

    ⚠️ ``x1`` 是**明细归列**的唯一可靠依据（见 ``_detail_rows``）：门诊票的
    「自费比例:10%」``x0=424`` 会落进金额列，只有按右边界 ``x1≈469`` 才能分到备注列。
    字段解析（``parse_invoice``）用不到 x1，但同一份词表两处共用，故一并取回。
    """
    import pymupdf  # 懒加载：仅在汇总时才需要

    doc = pymupdf.open(pdf_path)
    try:
        # 加密 PDF：pdfplumber 是在 open() 时就抛异常，PyMuPDF 的 open() 会成功、
        # 取词时才失败。这里提前判定并抛出，保证「这一张跳过并在日志里说明原因」的
        # 行为与切换前一致，而不是静默返回一份全空字段。
        if doc.needs_pass:
            raise ValueError("PDF 已加密，需要密码")
        return [[{"text": w[4], "top": w[1], "x0": w[0], "x1": w[2]}
                 for w in page.get_text("words")]
                for page in doc]
    finally:
        doc.close()


def parse_invoice(pdf_path, keep_pages=False):
    """解析单个 PDF，返回 (字段字典, 错误信息或 None)。

    ``keep_pages=True`` 时把页词表放进 ``fields["_pages"]``（``_Pages`` 实例），
    供**明细**提取复用同一份取词结果，省掉再解析一遍 PDF（一份票 15~30 ms）。
    该键以下划线开头，写表时不会被当成数据列。
    """
    fields = {
        "交款人": None,
        "票据号码": None,
        "开票日期": None,
        "金额合计（小写）": None,
        "医保统筹基金支付": None,
        "大病保险支付": None,
        "医疗救助支付": None,
        "票据类型": None,
        "住院号": None,
        "住院日期范围": None,
        "_住院区间": [],
    }
    try:
        # 用 _Pages 包一层：8 个字段轮流查询，每页文本只规范化一次
        pages_words = _Pages(_load_pages_words(pdf_path))

        # ⚠️ 字段提取也要在 try 内：畸形 / 损坏的 PDF 会返回缺字段的 word dict，
        #    _field_search 里的 gather_line 会去访问 x["top"] / x["x0"] 而抛异常。
        #    放在 try 外的话，一份坏票据会中断整个 for 循环 —— 前面已解析成功的
        #    几十张全部白做。这里改成单张失败只跳过这一张。
        fields["交款人"] = _field_search(pages_words, [("交款人：", False)])
        fields["票据号码"] = _field_search(
            pages_words, [("票据号码：", False), ("所属电子票据号码:", False)])
        raw_date = _field_search(pages_words, [("开票日期：", True)])
        fields["开票日期"] = _normalize_date(raw_date) if raw_date else None
        raw_amount = _field_search(pages_words, [("小写", False)])
        lower = _to_num(raw_amount) if raw_amount else None
        # 小写解析失败时，用「金额合计（大写）」兜底，避免金额漏识别
        if lower is None:
            raw_upper = _field_search(pages_words, [("大写", False)])
            upper = _cn_capital_to_num(raw_upper) if raw_upper else None
            if upper is not None:
                lower = upper
        fields["金额合计（小写）"] = lower
        fields["医保统筹基金支付"] = _to_num(
            _field_search(pages_words, [("医保统筹基金支付：", False)]))
        # 大病保险支付：与「医保统筹基金支付」同属票据右下角的基金支付区，
        # 版式与取值规则一致，故用同样的方式识别（全角/半角冒号由 _norm_colon 统一）。
        # 识别到该栏（含 0.00）即记为数值；整份票据没有这一栏时为 None，
        # 汇总表据此决定是否输出该列 —— 没识别到就整体忽略，不留空列。
        fields["大病保险支付"] = _to_num(
            _field_search(pages_words, [("大病保险支付：", False)]))
        # 医疗救助支付：同区块、同版式，同样处理（识别到 0.00 也算"有这一类目"）
        fields["医疗救助支付"] = _to_num(
            _field_search(pages_words, [("医疗救助支付：", False)]))

        # ---- 票据类型 / 住院号 / 住院日期区间 ----
        # 判据用「标签在不在」而不是「取到值没有」：住院号那格可能整格空白，
        # 但票仍是住院票。判定顺序固定：住院 > 门诊 > 未知，不靠文件名/目录猜。
        is_inpatient = (_has_label(pages_words, "住院时间")
                        or _has_label(pages_words, "住院号"))
        if is_inpatient:
            fields["票据类型"] = TYPE_INPATIENT
        elif _has_label(pages_words, "就诊日期"):
            fields["票据类型"] = TYPE_OUTPATIENT
        else:
            fields["票据类型"] = TYPE_UNKNOWN

        if is_inpatient:
            raw_no = _field_search(pages_words, [("住院号：", False)])
            m = _RE_HOSP_NO.search(raw_no or "")
            fields["住院号"] = m.group(1) if m else None
            raw_span = _field_search(pages_words, [("住院时间：", True)])
            ranges = _parse_hosp_ranges(raw_span)
            if not ranges:                      # 跨行断字兜底
                ranges = _scan_ranges_whole_page(pages_words)
            fields["_住院区间"] = ranges
            fields["住院日期范围"] = _range_text(ranges) if ranges else None

        if keep_pages:
            fields["_pages"] = pages_words
    except Exception as e:
        return fields, f"解析失败: {e}"

    return fields, None


# ---- 汇总表列定义 ----
# 固定列：无论票据有无该类目都会输出
_SUMMARY_BASE_FIELDS = ["文件名", "交款人", "票据号码", "开票日期",
                        "金额合计（小写）", "医保统筹基金支付"]


# 条件列：**识别到该类目才输出**（本批票据一张都没识别到 → 该列连同其汇总项整体省略）。
# 顺序即列序。将来再加新类目：这里加个名字 + parse_invoice 里取值即可，其余全自动。
_SUMMARY_COND_FIELDS = ["大病保险支付", "医疗救助支付"]


# 参与「可赔付金额」扣减的支付类字段：凡出现在表里的都要从合计总金额中减去
# （这些钱由医保基金 / 商业保险 / 医疗救助支付，患者并未实际支出）
_DEDUCT_FIELDS = ["医保统筹基金支付", "大病保险支付", "医疗救助支付"]


# ---- 住院相关列（追加在「是否重复」之后，既有列零位移）----
_TYPE_FIELD = "票据类型"
_HOSP_NO_FIELD = "住院号"
_RANGE_FIELD = "住院日期范围"
_DAYS_FIELD = "住院天数"
_PICK_FIELD = "住院统计"

# 「住院统计」取值：只有「采用」的票才把自己的日期贡献给统计；
# 「舍弃」= 与另一张票的 交款人/住院号/区间/金额 四要素全同（真重复票），只留序号小的那张
PICK_KEEP = "采用"
PICK_DROP = "舍弃"

_SUMMARY_HOSP_FIELDS = [_TYPE_FIELD, _HOSP_NO_FIELD, _RANGE_FIELD,
                        _DAYS_FIELD, _PICK_FIELD]

# 从解析结果拷进 row 的住院类字段（住院天数/住院统计 由写表阶段算，不在此列）
_SUMMARY_HOSP_SRC_FIELDS = [_TYPE_FIELD, _HOSP_NO_FIELD, _RANGE_FIELD]


_SUMMARY_ALL_FIELDS = _SUMMARY_BASE_FIELDS + _SUMMARY_COND_FIELDS


_AMOUNT_FIELD = "金额合计（小写）"


_POOL_FIELD = "医保统筹基金支付"


_TICKET_FIELD = "票据号码"


# 序号列：**不来自解析结果**，由写表时按明细顺序生成（1、2、3…），
# 放在最左侧。它同时也是「是否重复」互指文案里的编号基准
# （文案写「与序号 4、6 重复」，用户照着序号列就能直接找到那一行，
#   避免用 Excel 行号时与序号列差 2 造成找不到）。
_SEQ_FIELD = "序号"


SEQ_COL_WIDTH = 6


_AUX_TAG = "重复份"        # 辅助列标记值：同一票据号第 2 张及以后


_AUX_FIRST = "首份"        # 辅助列标记值：该票号的首张（空票号也算首份，不算重复）


# 辅助列标记值：解析失败 / 一个字都没取到的空行。
# 这类行照旧留在明细里（用户要看到「哪份 PDF 没解析出来」），但**不计入「票据张数」**
# —— 否则张数比金额多一张，统计块自相矛盾（审计 #8）。
_AUX_INVALID = "无效"


_AUX_HEADER = "首份/重复份/无效标记（辅助列，不参与展示）"


def _is_blank_row(row: dict) -> bool:
    """这一行是否「什么都没解析出来」（解析失败 / 空白扫描件）。

    判定只看基础列（文件名除外）是否**全部为空**：金额、票号、日期、交款人一个都
    没有的行，对统计没有任何意义，算进「票据张数」只会让张数与金额对不上。
    """
    if row.get("交款人") == "解析失败":
        return True
    for fld in _SUMMARY_BASE_FIELDS:
        if fld == "文件名":
            continue
        if row.get(fld) not in (None, ""):
            return False
    return True


def _total_label(field):
    """统计区「合计 XX」的显示名（统筹沿用历史叫法「合计总统筹金额」）。"""
    return "合计总统筹金额" if field == _POOL_FIELD else "合计" + field


def _dup_label(field):
    """统计区「重复票据」类项目的显示名。"""
    return "重复票据统筹合计" if field == _POOL_FIELD else "重复票据" + field + "合计"


def _inpatient_stats(rows, aux_flags, log=print):
    """R0 重复票判定 + R1 日期并集去重：**原地**填好每行的「住院天数」「住院统计」。

    返回 ``(总住院天数, 住院次数, 计入统计住院票数)``。

    R0（重复票判定，方案 B）：
        只有**四要素全部相同**才算同一张票的重复，判为重复票，只保留序号最小的一张、
        其余标 ``舍弃``：
        ``交款人`` + ``住院号`` + ``住院日期区间（逐段相同）`` + ``金额合计（小写）``。

        三种「看起来像重复、其实不是」的情形必须都采用（缺一就会丢票或丢日期）：
        · 同住院号、**区间不同** —— 住院期间分次结算 / 跨天补开，两张都是真票；
          日期交给 R1 合并，重叠的日子只算一次。
        · 同住院号、同区间、**金额不同** —— 同一次住院的两笔结算
          （实测样本里就有「一项 148 元、一项 1.2 万元」这种同日同号的分次结算）。
        · 住院号 / 交款人 / 金额**任一缺失** —— 不参与判重。缺值绝不能当「相同」用，
          否则两个「未知」会被判成同一张票，把真票整张删掉。

    R1（日期并集去重）：
        采用票按**交款人**聚合，(年,月,日) 为键取并集 —— 同一住院期间无论被几张票覆盖，
        每个日期只计一次；不同患者的同一天绝不合并（各算各的）。
        天数＝并集元素数，次数＝并集的连续段数。

    ⚠️ 「住院天数」列写的是**每票自身**的区间天数，所以合计**必然不等于**该列之和，
       只能用这里 R1 算出的静态值 —— 该列一写 SUM 就会偏大。
    """
    groups = {}
    for i, r in enumerate(rows):
        if r.get(_TYPE_FIELD) != TYPE_INPATIENT:
            continue
        r[_DAYS_FIELD] = ""
        r[_PICK_FIELD] = ""
        if aux_flags[i] == _AUX_INVALID:
            continue
        ranges = r.get("_住院区间") or []
        if not ranges:
            continue
        # 起止倒置（出院早于入院）：区间照写在「住院日期范围」列供人工核对，
        # 但不贡献任何日期（_date_set 的 while d < b 天然不进循环）。
        bad = [x for x in ranges if x[0] > x[1]]
        if bad:
            log(f"  [提示] {r.get('文件名')} 住院区间起止倒置，不参与天数"
                f"：{_range_text(bad)}")

        no = (r.get(_HOSP_NO_FIELD) or "").strip()
        payee = (r.get("交款人") or "").strip()
        amt = r.get(_AMOUNT_FIELD)
        # ⚠️ 金额在 rows 里是「数值或空串」（summarize_invoices 已把 None 换成 ""），
        #    所以必须用 isinstance 判数值，不能写 `is not None` —— 空串会漏过去，
        #    一堆没识别出金额的票就被判成「金额相同」。
        can_dedup = bool(no) and bool(payee) and isinstance(amt, (int, float))
        if can_dedup:
            # 区间规范化：逐段排序后转元组才能当键（多段且书写顺序不同也算同一区间）
            rng = tuple(sorted((a, b) for a, b in ranges))
            key = ("D", payee, no, rng, round(float(amt), 2))
        else:
            key = ("S", i)          # 缺要素：独立成组，永不与他人合并
        groups.setdefault(key, []).append(i)

    for key, idxs in groups.items():
        # 首份优先（同票号重复导入时不挤掉真票），其余序号小者胜，结果确定可复现
        idxs.sort(key=lambda i: (0 if aux_flags[i] == _AUX_FIRST else 1, i))
        keep = idxs[0]
        days = len(_date_set(rows[keep]["_住院区间"]))
        rows[keep][_PICK_FIELD] = PICK_KEEP
        rows[keep][_DAYS_FIELD] = days
        for i in idxs[1:]:
            rows[i][_PICK_FIELD] = PICK_DROP
            rows[i][_DAYS_FIELD] = ""
            log(f"  重复票（住院号 {key[2]}、区间 {_range_text(key[3])}、"
                f"金额 {key[4]:.2f} 全同）：保留序号 {keep + 1}"
                f"（{rows[keep].get('文件名')}），舍弃序号 {i + 1}"
                f"（{rows[i].get('文件名')}）")

    # ---- 按交款人聚合采用票的日期集合（并集 ⇒ 同一日期只计一次）----
    # 只收「首份 + 采用」：与统计块 COUNTIFS(辅助列="首份") 严格同口径。
    by_payee = {}
    for i, r in enumerate(rows):
        if aux_flags[i] != _AUX_FIRST or r.get(_PICK_FIELD) != PICK_KEEP:
            continue
        payee = (r.get("交款人") or "").strip()
        if not payee:                       # 缺交款人：该票独立成一份集合
            payee = f"__single__{i}"
        by_payee.setdefault(payee, set()).update(_date_set(r["_住院区间"]))

    total_days = sum(len(s) for s in by_payee.values())
    total_segs = sum(_segments(s) for s in by_payee.values())
    kept = sum(1 for i, r in enumerate(rows)
               if aux_flags[i] == _AUX_FIRST and r.get(_PICK_FIELD) == PICK_KEEP)
    return total_days, total_segs, kept



def _inject_formula_cache(xlsx_path, values):
    """把公式的计算结果写回单元格缓存值 ``<v>``（**公式本身保留**）。

    背景：openpyxl 只写公式、不计算结果，单元格里留的是空 ``<v />``。Excel / WPS 打开会
    重算，所以本机看着正常；但**不重算公式的查看器**（腾讯文档在线预览、部分网盘预览、
    ``pandas.read_excel`` / ``openpyxl(data_only=True)``）读到的是空值 —— 统计栏显示 0
    或空白，看着像算错了。这里按公式语义把结果写回，任何查看器都能直接看到数值。

    ``values``：``{单元格引用（如 "L2"）: (值, 是否文本)}``；返回命中的单元格数。
    """
    import zipfile
    from xml.sax.saxutils import escape

    if not values:
        return 0

    sheet = "xl/worksheets/sheet1.xml"
    # ⚠️ 匹配一个完整单元格时，必须兼顾自闭合空单元格：若写成
    #    '<c [^>]*r="..."[^>]*>.*?</c>'，遇到 <c r="D18" s="9"/> 时 `>` 会匹配到它自己的
    #    `>`，随后 `.*?</c>` 一路吞掉**紧跟其后的那个单元格**，导致后者漏注入。
    cell_re = re.compile(r"<c\b[^>]*?(?:/>|>.*?</c>)", re.S)
    ref_re = re.compile(r'\br="([A-Z]+)(\d+)"')
    empty_v = re.compile(r"<v\s*/>|<v>\s*</v>")

    def _num_str(v):
        if isinstance(v, bool):
            return "1" if v else "0"
        if isinstance(v, int):
            return str(v)
        s = ("%.10f" % float(v)).rstrip("0").rstrip(".")
        return s or "0"

    def _patch(m):
        cell = m.group(0)
        rm = ref_re.search(cell)
        if not rm:
            return cell
        ref = rm.group(1) + rm.group(2)
        if ref not in values:
            return cell
        val, is_text = values[ref]
        text = str(val) if is_text else _num_str(val)
        head, sep, body = cell.partition(">")
        if is_text and ' t="' not in head:
            head = head.replace("<c ", '<c t="str" ', 1)
        body, n = empty_v.subn("<v>%s</v>" % escape(text), body)
        if n == 0:                       # 本来就没有 <v>，补在 </c> 之前
            body = body.replace("</c>", "<v>%s</v></c>" % escape(text))
        return head + sep + body

    zin = zipfile.ZipFile(xlsx_path, "r")
    try:
        items = [(it, zin.read(it.filename)) for it in zin.infolist()]
    finally:
        zin.close()

    hit = 0
    out = []
    for it, data in items:
        if it.filename == sheet:
            xml = data.decode("utf-8")
            hit = sum(1 for ref in values if ('r="%s"' % ref) in xml)
            data = cell_re.sub(_patch, xml).encode("utf-8")
        out.append((it, data))

    # ⚠️ 直接覆写目标文件。不要用「临时文件 + os.replace」：目标被 Office / 预览器打开时，
    #    os.replace 需要目标文件的 DELETE 权限 → PermissionError(WinError 5)；
    #    而普通写入（截断重写）是放行的（openpyxl 的 wb.save 就是这么保存的）。
    zout = zipfile.ZipFile(xlsx_path, "w", zipfile.ZIP_DEFLATED)
    try:
        for it, data in out:
            zout.writestr(it, data)
    finally:
        zout.close()
    return hit


# =====================================================================
# 收费明细（「发票明细汇总」sheet）
#
# 列边界由 8 份真实票据的坐标实测得出。归列一律看 **x1（右边界）**：
# 门诊票的「自费比例:10%」x0=424，按 x0 会落进金额列被粘成一坨；按 x1≈469
# 才能干净地分到备注列。三列右边界实测非常稳定：金额 x1≈388、备注 x1≈467、
# 小计/合计 x1≈505。
# =====================================================================

_D_NAME_MAX = 170.0              # 项目名称列右界（x0）
_D_QTY_X1_MAX = 300.0            # 数量/单位列右界（x1≈222~243）
_D_AMT_X1 = (380.0, 400.0)       # 金额列右界区间（x1≈388）
_D_NOTE_X1 = (400.0, 500.0)      # 备注列右界区间（x1≈467~469）
_D_TOTAL_X1 = 500.0              # 小计/合计金额（x1≈505）→ 不属于明细行，丢弃

# 数量/单位形如 "9.00/日"、"1/次"；大类汇总行是单独的 "/"
_D_NUM_RE = re.compile(r"^\s*([\d,]*\.?\d+)\s*/\s*(\S*)\s*$")
_D_AMT_RE = re.compile(r"^\s*([\d,]+(?:\.\d+)?)\s*$")

_TYPE_ROW = "行类型"
_CAT_ROW = "类别"
_ITEM_ROW = "条目"
_NOTE_ROW = "说明"

_DETAIL_SHEET = "发票明细汇总"

_DETAIL_FIELDS = ["标题", "序号", "文件名", "交款人", "票据号码", "开票日期",
                  "金额合计（小写）", "票据类型", "住院号", "住院日期范围",
                  _TYPE_ROW, _CAT_ROW, "品名/服务内容", "单位", "数量", "金额", "备注"]


def _rows_by_top(words, tol=2.0):
    """把一页的词按纵坐标聚成行（``abs(Δtop) <= 2`` 视为同一行），行内按 x0 排序。

    票据明细表的行高很小，同一行的词 top 会有 0.5~1 pt 抖动；``tol=2`` 是
    8 份样本实测的稳定阈值。
    """
    buckets = []
    for w in sorted(words, key=lambda x: (x["top"], x["x0"])):
        for b in buckets:
            if abs(b["top"] - w["top"]) <= tol:
                b["words"].append(w)
                break
        else:
            buckets.append({"top": w["top"], "words": [w]})
    return [b["words"] for b in buckets]


def _detail_header(rows):
    """在本页的行里找明细表头行，返回 ``(表头行, 是否有「数量/单位」列)``。

    找不到返回 ``(None, False)``。判据是「项目名称」+ 至少一个金额/数量列标题。

    ⚠️ 不能只认「医疗收费明细」这个标题：有的票（横版三联、整页被缩放到 538×360）
    整页**没有**这个标题，只有「项目名称 / 金额（元） / 备注」三列表头，旧判据会
    整页跳过，结果该票在明细表里一条都没有。
    """
    for ws in rows:
        texts = [w["text"] for w in ws]
        if "项目名称" not in texts:
            continue
        has_qty = any("数量" in t for t in texts)
        has_amt = any(t.startswith("金额") for t in texts)
        if has_qty or has_amt:
            return ws, has_qty
    return None, False


def _detail_rows_abs(rows):
    """**明细页**（A4 单联、表头带「数量/单位」）：沿用 8 份样本实测的绝对列边界。"""
    out = []
    in_table = False
    for ws in rows:
        texts = [w["text"] for w in ws]
        if "项目名称" in texts and "数量/单位" in texts:
            in_table = True
            continue
        if not in_table:
            continue
        if any("收款单位" in t for t in texts):     # 页脚 / 盖章行
            in_table = False
            continue
        name = qty = amt = note = ""
        for w in ws:
            if w["x1"] >= _D_TOTAL_X1:              # 小计 / 合计
                continue
            if w["x0"] <= _D_NAME_MAX:
                name += w["text"]
            elif w["x1"] <= _D_QTY_X1_MAX:
                qty += w["text"]
            elif _D_AMT_X1[0] <= w["x1"] <= _D_AMT_X1[1]:
                amt += w["text"]
            elif _D_NOTE_X1[0] <= w["x1"] < _D_NOTE_X1[1]:
                note += w["text"]
        name = name.strip()
        if name in ("小计", "合计"):
            continue
        if not name and not qty and not amt:
            continue
        out.append({"name": name, "qty_raw": qty.strip(),
                    "amt": amt.strip(), "note": note.strip(),
                    "x0": ws[0]["x0"]})
    return out


def _detail_rows_scaled(rows, hdr):
    """**汇总联**（横版三联 / 整页缩放）：绝对坐标全失效，按本页表头相对定界。

    名称列右界取本页「金额（元）」表头的 ``x0``——表头左对齐、数据右对齐，所以
    表头的左边界才等于金额列的起点（实测缩放页金额 x1 恒为 138.7，而表头 x0=94.1）。
    金额按**形态**识别（纯数字），不靠坐标，缩放多少都不影响。
    遇到「金额合计 / 小计 / 合计」即终止，否则下方「其他信息」区块会被当成明细行。
    """
    amt_x0 = min((w["x0"] for w in hdr if w["text"].startswith("金额")), default=None)
    name_right = (amt_x0 - 2.0) if amt_x0 is not None else _D_NAME_MAX
    out = []
    in_table = False
    for ws in rows:
        texts = [w["text"] for w in ws]
        if any("项目名称" in t for t in texts) and any(t.startswith("金额") for t in texts):
            in_table = True
            continue
        if not in_table:
            continue
        if any("收款单位" in t for t in texts):     # 页脚 / 盖章行
            break
        # 合计行之后是「其他信息」区块（预缴/住院号/医保支付…），必须在此收口
        if any(t.startswith("金额合计") or t in ("小计", "合计") for t in texts):
            break
        name = amt = note = ""
        for w in ws:
            t = w["text"]
            if w["x0"] < name_right:
                name += t
            elif _D_AMT_RE.match(t):
                amt += t
            else:
                note += t
        name = name.strip()
        if not name and not amt:
            continue
        out.append({"name": name, "qty_raw": "", "amt": amt.strip(),
                    "note": note.strip(), "x0": ws[0]["x0"],
                    "_name_right": name_right})
    return out


def _detail_rows(pages):
    """从页词表提取收费明细行。

    返回 ``[{"name", "qty_raw", "amt", "note", "x0"}, ...]``；跨行断开的药名
    （没有数量也没有金额、且落在名称列）会并入上一行。

    两种版面都支持：
    · **明细页**（表头带「数量/单位」，A4 单联）→ :func:`_detail_rows_abs`。
    · **汇总联**（横版三联、整页缩放）→ :func:`_detail_rows_scaled`。

    ⚠️ 汇总联**只在整张票没有任何明细页时**才启用：有的票全票只有一页汇总联、
    一行「其他住院费用」，不收就一条明细都没有；而另一些票既有明细页又有汇总联，
    它的汇总联是分类小计（床位费/诊察费/检查费…），收进来会与原明细**双倍计入**，
    必须跳过。
    """
    if not isinstance(pages, _Pages):
        pages = _Pages(pages)

    # 第一遍：逐页判版面，顺便把已经聚好的行缓存下来（避免重复聚类）
    scanned = []
    for words, norm in pages:
        rows = _rows_by_top(words)
        hdr, has_qty = _detail_header(rows)
        if hdr is None:
            continue
        scanned.append((rows, hdr, has_qty, "医疗收费明细" in "".join(norm)))

    out = []
    titled = [s for s in scanned if s[3]]
    if titled:
        # 有专门的「医疗收费明细」附页 ⇒ 只认这些页。
        # ⚠️ 此时绝不能顺手把票据主页也收进来：门诊票主页同样有「项目名称/金额」
        #    表头，但它下半张是「业务流水号 / 医保统筹支付 / 个人现金支付…」的
        #    其他信息区块，收进来会多出七八条垃圾行（实测门诊票由 2 条变 9 条）。
        chosen = titled
    else:
        # 整票没有明细附页 ⇒ 票据主页上的项目栏就是全部明细（有的票只有
        # 一行「其他住院费用」）。只取**第一页**：三联票据若拆成三页，
        # 三份内容完全相同，全收会把金额算成三倍。
        chosen = scanned[:1]

    for rows, hdr, has_qty, _t in chosen:
        out.extend(_detail_rows_abs(rows) if has_qty
                   else _detail_rows_scaled(rows, hdr))

    merged = []
    for d in out:
        # 续行合并用**本页**的名称列右界：缩放页的名称列到 92 就结束，
        # 沿用 A4 的 170 会把金额格（x0≈116）当成续行药名粘到上一行。
        nright = d.pop("_name_right", _D_NAME_MAX)
        if (not d["qty_raw"] and not d["amt"] and merged
                and d["x0"] <= nright):
            merged[-1]["name"] += d["name"]     # 续行：并入上一行的品名
        else:
            merged.append(d)
    return merged


def _split_qty(s):
    """``"9.00/日"`` → ``(9.0, "日")``；无法解析 → ``(None, "")``。"""
    m = _D_NUM_RE.match(s or "")
    if not m:
        return (None, "")
    try:
        q = float(m.group(1).replace(",", ""))
    except ValueError:
        return (None, "")
    return (q, m.group(2) or "")


def _detail_amount(s):
    m = _D_AMT_RE.match(s or "")
    if not m:
        return None
    try:
        return float(m.group(1).replace(",", ""))
    except ValueError:
        return None


def _write_detail_sheet(wb, rows, fill, font, border, center, money_fmt, log=print):
    """追加「发票明细汇总」sheet：每票一个标题行 + 类别行 + 条目行。

    明细是**事实记录**：被 R0 舍弃的票、重复导入的重复份，明细一律照常输出
    （舍弃只针对住院日期统计，不是把票丢掉）。
    """
    ws = wb.create_sheet(_DETAIL_SHEET)
    ws.append(_DETAIL_FIELDS)
    for c in range(1, len(_DETAIL_FIELDS) + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = fill
        cell.font = font
        cell.alignment = center
        cell.border = border

    n_items = 0
    for i, r in enumerate(rows):
        pages_ready = "_明细" in r
        head = {
            "标题": "",
            "序号": i + 1,
            "文件名": r.get("文件名") or "",
            "交款人": r.get("交款人") or "",
            "票据号码": r.get("票据号码") or "",
            "开票日期": r.get("开票日期") or "",
            "金额合计（小写）": r.get("金额合计（小写）"),
            "票据类型": r.get(_TYPE_FIELD) or "",
            "住院号": r.get(_HOSP_NO_FIELD) or "",
            "住院日期范围": r.get(_RANGE_FIELD) or "",
            _TYPE_ROW: _NOTE_ROW,
        }
        # 标题行（票级字段）。第 1 行额外写表标题。
        row_vals = [head.get(f, "") for f in _DETAIL_FIELDS]
        if i == 0:
            row_vals[0] = _DETAIL_SHEET
        ws.append(row_vals)
        for c in range(1, len(_DETAIL_FIELDS) + 1):
            cell = ws.cell(row=ws.max_row, column=c)
            if isinstance(cell.value, str):
                cell.data_type = "s"
            cell.alignment = center
            cell.border = border

        items = (r.get("_明细") or []) if pages_ready else []
        if not items:
            note = {"品名/服务内容": "（该票据无收费明细页）", _TYPE_ROW: _NOTE_ROW}
            ws.append([note.get(f, "") for f in _DETAIL_FIELDS])
            for c in range(1, len(_DETAIL_FIELDS) + 1):
                cell = ws.cell(row=ws.max_row, column=c)
                if isinstance(cell.value, str):
                    cell.data_type = "s"
                cell.alignment = center
                cell.border = border
            continue

        cat = ""
        for d in items:
            if d["qty_raw"] == "/":                 # 大类汇总行（数量列印的是 "/"）
                cat = d["name"].rstrip(":：").strip()
                vals = {"品名/服务内容": cat or d["name"], _TYPE_ROW: _CAT_ROW,
                        _CAT_ROW: cat}
            else:
                q, unit = _split_qty(d["qty_raw"])
                vals = {"品名/服务内容": d["name"], _TYPE_ROW: _ITEM_ROW,
                        _CAT_ROW: cat, "单位": unit, "数量": q,
                        "金额": _detail_amount(d["amt"]), "备注": d["note"]}
                n_items += 1
            ws.append([vals.get(f, "") for f in _DETAIL_FIELDS])
            ridx = ws.max_row
            for c in range(1, len(_DETAIL_FIELDS) + 1):
                cell = ws.cell(row=ridx, column=c)
                # 品名/备注来自 PDF，用户可控 ⇒ 显式字符串，堵住公式注入
                if isinstance(cell.value, str):
                    cell.data_type = "s"
                cell.alignment = center
                cell.border = border
            ws.cell(row=ridx, column=_DETAIL_FIELDS.index("金额") + 1).number_format = money_fmt

    widths = [16, 6, 26, 14, 18, 14, 16, 10, 14, 26, 10, 18, 34, 10, 10, 12, 18]
    from openpyxl.utils import get_column_letter
    for c, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = "A2"
    log(f"  明细 sheet：{len(rows)} 张票，条目行 {n_items} 条")
    return n_items


def _write_summary_excel(rows, out_path, include_cond=(), detail=False, log=print):
    """把解析结果写成汇总 Excel。

    rows：``[{"字段名": 值, ...}, ...]``，值为 None 表示该票据没有这一栏。
    include_cond：需要输出的条件列集合（未识别到的条件列整体省略）。
    detail：是否追加「发票明细汇总」sheet（收费明细逐条）。
    """
    # 懒加载 openpyxl：仅在真正写 Excel 时才导入，缩短启动时间
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter

    _SUMMARY_FILL = PatternFill("solid", fgColor="1F4E78")
    _SUMMARY_FONT = Font(bold=True, color="FFFFFF", size=11)
    _SUMMARY_THIN = Side(style="thin", color="BFBFBF")
    _SUMMARY_BORDER = Border(left=_SUMMARY_THIN, right=_SUMMARY_THIN,
                              top=_SUMMARY_THIN, bottom=_SUMMARY_THIN)
    _SUMMARY_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
    # 金额显示格式：不用千分位分隔（避免外部工具解析 / 二次计算出错），仅保留两位小数
    _MONEY_FMT = "0.00"

    # ---- 列布局（全部按列名定位，增删列都不需要改硬编码列号）----
    #   序号 | 明细列 … | 是否重复 | 住院五列 | 间隔 | 左块「统计（剔重后）」标签/数值
    #        | 间隔 | 右块「重复票据」标签/数值 | 辅助列（隐藏）
    cond_in_table = [f for f in _SUMMARY_COND_FIELDS if f in include_cond]
    headers = ([_SEQ_FIELD] + list(_SUMMARY_BASE_FIELDS) + cond_in_table
               + ["是否重复"] + list(_SUMMARY_HOSP_FIELDS))
    # 「是否重复」夹在中间，不再是"最后一列"，所以按名字剔掉而不是切尾巴
    data_fields = [f for f in headers if f != "是否重复"]
    ncols = len(headers)
    col_of = {name: i + 1 for i, name in enumerate(headers)}
    col_letter = {name: get_column_letter(c) for name, c in col_of.items()}
    # 金额类列（金额合计 + 各支付列）：写数字、套两位小数格式、合计行求和。
    # ⚠️ 住院天数是**整数**、不是金额：必须显式排除，否则会被套上 0.00、
    #    合计行生成 SUM（跨票去重后合计会小于行级之和，SUM 必错）。
    _TEXT_FIELDS = (_SEQ_FIELD, "文件名", "交款人", "票据号码", "开票日期",
                    _TYPE_FIELD, _HOSP_NO_FIELD, _RANGE_FIELD, _PICK_FIELD)
    money_fields = [f for f in data_fields
                    if f not in _TEXT_FIELDS and f != _DAYS_FIELD]
    deduct_fields = [f for f in _DEDUCT_FIELDS if f in col_of]
    # 两个统计块 + 隐藏在它们右侧的辅助列，列号全部由数据列数推算
    stat_label_col, stat_val_col = ncols + 2, ncols + 3      # 左块「统计（剔重后）」
    dup_label_col, dup_val_col = ncols + 5, ncols + 6        # 右块「重复票据」
    aux_col_idx = ncols + 7                                  # 辅助列（隐藏）
    aux_col = get_column_letter(aux_col_idx)

    wb = Workbook()
    ws = wb.active
    ws.title = "发票汇总"

    ws.append(headers)
    for c in range(1, ncols + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = _SUMMARY_FILL
        cell.font = _SUMMARY_FONT
        cell.alignment = _SUMMARY_CENTER
        cell.border = _SUMMARY_BORDER

    # 表头批注：说明「为什么行级天数加起来比合计大」。不写清楚，用户看到
    # 5+9+9=23 而合计 14，第一反应必然是「算错了」。
    _cmt = Comment(
        "本票自身住院区间天数：入院日起算、出院日不计（[入院, 出院)）。\n\n"
        "「总住院天数」按日期去重统计：同一住院期间被多张票覆盖时，同一天只算一次，\n"
        "所以合计会小于本列各行之和（例：5+9+9=23，合计 14）。\n"
        "这不是漏算，是同一批日期不应重复计入。", "InvoiceQR")
    _cmt.width, _cmt.height = 330, 140
    ws.cell(row=1, column=col_of[_DAYS_FIELD]).comment = _cmt

    _cmt2 = Comment(
        "采用＝本票日期计入住院统计。\n"
        "舍弃＝本票与另一张票的 交款人/住院号/住院日期区间/金额 全部相同（真重复票），\n"
        "只保留序号最小的一张；其余留空天数，以免被误加。\n\n"
        "同住院号但区间或金额不同（如住院期间分次结算）不属重复票，两张都「采用」，\n"
        "重叠的日期由统计自动合并。", "InvoiceQR")
    _cmt2.width, _cmt2.height = 330, 150
    ws.cell(row=1, column=col_of[_PICK_FIELD]).comment = _cmt2

    # ---- 同票号分组与去重判定（**全部在程序侧算好**，不交给公式）----
    # ⚠️ 千万不要退回「=IF(AND(票号<>"",COUNTIF(票号累计区间,票号)>1),"重复份","首份")」：
    #    票号通常是 19 位纯数字，而 Excel / WPS / 腾讯文档的 SUMIF / COUNTIF 会把
    #    「长得像数字的文本」内部转成数字再比较，双精度浮点只有 15~16 位有效数字 ——
    #    同前缀的票号会全部塌陷成同一个值、被当成同一张票（实测 16 行 19 位票号里
    #    15 行被判「重复份」，「票据张数」由 13 错成 1）。放在这里用 Counter 判定，
    #    既准确，又天然与「是否重复」列口径一致。
    _ticket_counts = Counter()
    for r in rows:
        tn = r.get(_TICKET_FIELD)
        if tn:
            _ticket_counts[tn] += 1

    # 同票号各自的**明细序号**（就是「序号」列里那个 1、2、3…），用于互指文案
    _dup_group_rows = {}
    for i, r in enumerate(rows):
        tn = r.get(_TICKET_FIELD)
        if tn and _ticket_counts[tn] >= 2:
            _dup_group_rows.setdefault(tn, []).append(i + 1)

    # 每行的「首份 / 重复份 / 无效」：同票号第 2 张及以后算「重复份」；
    # 空票号（识别失败）不算重复，记「首份」；解析失败 / 全空的行记「无效」，
    # 明细照样保留，但不计入「票据张数」（张数才与金额口径一致，见审计 #8）。
    _seen_ticket = Counter()
    aux_flags = []
    for r in rows:
        if _is_blank_row(r):
            aux_flags.append(_AUX_INVALID)
            continue
        tn = r.get(_TICKET_FIELD)
        _seen_ticket[tn] += 1
        aux_flags.append(_AUX_TAG if (tn and _seen_ticket[tn] > 1) else _AUX_FIRST)

    # ---- 住院统计（R0 重复票判定 → R1 日期并集去重）----
    # 必须在**写行之前**跑完：它要往每行里回填「住院天数」「住院统计」。
    # 也必须在 aux_flags 之后：判重要用「首份优先」避免重复导入的同一张票挤掉真票。
    total_days, total_segs, kept_cnt = _inpatient_stats(rows, aux_flags, log=log)
    if total_days or total_segs:
        log(f"  住院统计：计入 {kept_cnt} 张票，去重后 {total_days} 天 / {total_segs} 次")

    for i, r in enumerate(rows):
        tn = r.get(_TICKET_FIELD)
        # 「是否重复」列：不再只标「是」，改为**互指序号**（序号列里的编号），
        # 一眼能看出与哪几行是同一张票；用序号而不是 Excel 行号，免得跟序号列差 2 对不上。
        if tn and _ticket_counts[tn] >= 2:
            others = [x for x in _dup_group_rows[tn] if x != i + 1]
            dup = "与序号" + "、".join(str(x) for x in others) + "重复"
        else:
            dup = ""
        # 按 headers 顺序逐列取值（「是否重复」夹在中间、后面还有住院五列，
        # 不能再拼成"values + [dup]"那种"重复列永远在最后"的写法）
        values = []
        for f in headers:
            if f == _SEQ_FIELD:                     # 序号：按明细顺序 1、2、3…
                values.append(i + 1)
            elif f == "是否重复":
                values.append(dup)
            else:
                v = r.get(f)
                # ⚠️ 用 is not None 而不是 or：住院天数 0 天（同日入院出院）
                #    是真值，写成 "" 就变成"没识别到"，语义全错。
                values.append(v if v is not None else "")
        ws.append(values)
        row_idx = ws.max_row
        for c in range(1, ncols + 1):
            cell = ws.cell(row=row_idx, column=c)
            # ⚠️ 明细里的文本全部来自 PDF / 文件名，属用户可控内容。openpyxl 见到
            #    以 "=" 开头的字符串会把 data_type 判成 'f'（真公式）：既是安全隐患，
            #    又因为 _inject_formula_cache 的缓存里没有它，非重算查看器里显示空白。
            #    这里统一把文本格显式定为字符串类型，堵住公式注入。
            if isinstance(cell.value, str):
                cell.data_type = "s"
            cell.border = _SUMMARY_BORDER
            cell.alignment = _SUMMARY_CENTER
        # 序号列写的是整数，套整数格式（不显示小数）
        ws.cell(row=row_idx, column=col_of[_SEQ_FIELD]).number_format = "0"
        # 住院天数是整数，单独套 "0"（它不在 money_fields 里，不会被套成 0.00）
        ws.cell(row=row_idx, column=col_of[_DAYS_FIELD]).number_format = "0"
        # 金额列写入的是数字，套两位小数金额格式；
        # 空字符串（解析失败/缺失）保持为空，不影响求和。
        for f in money_fields:
            v = ws.cell(row=row_idx, column=col_of[f]).value
            if isinstance(v, (int, float)):
                ws.cell(row=row_idx, column=col_of[f]).number_format = _MONEY_FMT
        # 辅助列：写**文本字面量**（不是公式），供两个统计块的 SUMIF / COUNTIF 使用。
        # 多张同号票据里只有「重复份」计入「重复票据…合计」；
        # 首张已计入「统计（剔重后）」各项，明细行本身全部保留、不做删改。
        ws.cell(row=row_idx, column=aux_col_idx, value=aux_flags[i])

    last = ws.max_row
    if last >= 2:
        # 合计行：各金额列分别求和
        total_row = [""] * ncols
        # 「合计」写在「文件名」列（序号列留空，免得跟序号混在一起）
        total_row[col_of["文件名"] - 1] = "合计"
        for f in money_fields:
            L = col_letter[f]
            total_row[col_of[f] - 1] = f"=SUM({L}2:{L}{last})"
        # 合计行的住院天数＝**去重后**全表天数，写静态值。
        # ⚠️ 绝不能写 =SUM(住院天数列)：跨票/跨患者去重后，合计会**小于**行级之和
        #    （本批 5+9=14 只是碰巧相等）；一旦出现同日住院或票内多区间重叠，
        #    SUM 立刻偏大。这里必须用 _inpatient_stats 算好的 total_days。
        if kept_cnt:
            total_row[col_of[_DAYS_FIELD] - 1] = total_days
        ws.append(total_row)
        for c in range(1, ncols + 1):
            cell = ws.cell(row=ws.max_row, column=c)
            cell.font = Font(bold=True)
            cell.border = _SUMMARY_BORDER
            cell.alignment = _SUMMARY_CENTER
            cell.fill = PatternFill("solid", fgColor="DDEBF7")
        for f in money_fields:
            ws.cell(row=ws.max_row, column=col_of[f]).number_format = _MONEY_FMT
        ws.cell(row=ws.max_row, column=col_of[_DAYS_FIELD]).number_format = "0"

    # ---- 两个统计块（列号由数据列数推算；行号先按标签顺序算好，再拼公式）----
    stat_vcol = get_column_letter(stat_val_col)
    dup_vcol = get_column_letter(dup_val_col)
    stat_first_row = 2                                # 第 1 行是块标题，数据从第 2 行起
    amount_col = col_letter[_AMOUNT_FIELD]
    aux_rng = f"{aux_col}2:{aux_col}{last}"           # 辅助列（仅数据行区间）
    first_crit = f'"{_AUX_FIRST}"'
    tag_crit = f'"{_AUX_TAG}"'

    # 左块「统计（剔重后）」：**每一项都只统计「首份」** —— 即剔除重复票据之后的口径。
    left_labels = (["票据张数", "合计总金额"]
                   + [_total_label(f) for f in deduct_fields]
                   + ["可赔付金额",
                      "住院票张数", "计入统计住院票数", "住院次数", "总住院天数"])
    left_row = {lab: stat_first_row + i for i, lab in enumerate(left_labels)}
    # 可赔付金额 = 合计总金额 − 各支付类合计（统筹 / 大病保险 / 医疗救助 …
    # 这些钱由基金 / 保险 / 救助支付，患者并未实际支出）
    deduct_cells = [f"{stat_vcol}{left_row[_total_label(f)]}" for f in deduct_fields]
    left_items = [
        ("票据张数", f"=COUNTIF({aux_rng},{first_crit})"),
        ("合计总金额",
         f"=SUMIF({aux_rng},{first_crit},{amount_col}2:{amount_col}{last})"),
    ]
    for f in deduct_fields:
        L = col_letter[f]
        left_items.append(
            (_total_label(f), f"=SUMIF({aux_rng},{first_crit},{L}2:{L}{last})"))
    left_items.append(
        ("可赔付金额",
         # ⚠️ 套一层 MAX(0, …)：金额列整体没识别出来时，减去统筹会得到负数，
         #    用户看到一个「-500」只会怀疑算错（审计 #9）。
         f"=MAX(0,{stat_vcol}{left_row['合计总金额']}-"
         + "-".join(deduct_cells) + ")"))

    # ---- 住院四项（票口径 / 判重后 / 去重后）----
    # ⚠️ 几个数互不相等是**正常**的，不是算错：
    #    · 住院票张数 3 —— 票口径，含被判为重复票的那张
    #    · 计入统计住院票数 —— 判重后真正参与日期统计的票
    #    · 住院次数 1 —— 日期并集的连续段数
    #    · 总住院天数 14 —— 日期并集元素数；**小于行级「住院天数」之和**（同一天只算一次）
    type_rng = f"{col_letter[_TYPE_FIELD]}2:{col_letter[_TYPE_FIELD]}{last}"
    pick_rng = f"{col_letter[_PICK_FIELD]}2:{col_letter[_PICK_FIELD]}{last}"
    inpat_crit = f'"{TYPE_INPATIENT}"'
    keep_crit = f'"{PICK_KEEP}"'
    inpat_cnt = sum(1 for r, fl in zip(rows, aux_flags)
                    if fl == _AUX_FIRST and r.get(_TYPE_FIELD) == TYPE_INPATIENT)
    left_items.append(
        ("住院票张数", f"=COUNTIFS({type_rng},{inpat_crit},{aux_rng},{first_crit})"))
    left_items.append(
        ("计入统计住院票数",
         f"=COUNTIFS({type_rng},{inpat_crit},{pick_rng},{keep_crit},"
         f"{aux_rng},{first_crit})"))
    # 后两项是**静态值**，不是公式：去重结果无法用 Excel 公式表达
    left_items.append(("住院次数", total_segs))
    left_items.append(("总住院天数", total_days))

    # 右块「重复票据」：只累计「重复份」（同票号第 2 张及以后），首张不重复计入
    right_items = [
        ("重复票据张数", f"=COUNTIF({aux_rng},{tag_crit})"),
        ("重复票据金额合计",
         f"=SUMIF({aux_rng},{tag_crit},{amount_col}2:{amount_col}{last})"),
    ]
    for f in deduct_fields:
        L = col_letter[f]
        right_items.append(
            (_dup_label(f), f"=SUMIF({aux_rng},{tag_crit},{L}2:{L}{last})"))

    count_labels = ("票据张数", "重复票据张数",
                    "住院票张数", "计入统计住院票数", "住院次数", "总住院天数")
    for lcol, vcol, title, items in (
            (stat_label_col, stat_val_col, "统计（剔重后）", left_items),
            (dup_label_col, dup_val_col, "重复票据", right_items)):
        for col, text in ((lcol, title), (vcol, "数值")):
            tc = ws.cell(row=1, column=col, value=text)
            tc.fill = _SUMMARY_FILL
            tc.font = _SUMMARY_FONT
            tc.alignment = _SUMMARY_CENTER
            tc.border = _SUMMARY_BORDER
        for i, (label, formula) in enumerate(items):
            rrow = stat_first_row + i
            lc = ws.cell(row=rrow, column=lcol, value=label)
            lc.font = Font(bold=True, color="1F4E78")
            lc.alignment = Alignment(horizontal="left", vertical="center")
            lc.border = _SUMMARY_BORDER
            vc = ws.cell(row=rrow, column=vcol, value=formula)
            vc.font = Font(bold=True)
            vc.alignment = _SUMMARY_CENTER
            vc.border = _SUMMARY_BORDER
            vc.number_format = "0" if label in count_labels else _MONEY_FMT

    # 辅助列表头 + 隐藏（只为两块统计的 SUMIF / COUNTIF 服务，不影响阅读）
    ac = ws.cell(row=1, column=aux_col_idx, value=_AUX_HEADER)
    ac.font = Font(size=9, color="808080")

    widths = [SEQ_COL_WIDTH, 26, 14, 18, 14, 16, 18]   # 序号 + 基础列
    widths += [18] * len(cond_in_table)                # 条件列
    # ⚠️ 列宽是**按位置**硬编码的：在「是否重复」之后插了 5 列，这里必须同步
    #    插 5 个宽度，否则从「是否重复」开始后面每一列的宽度都会串到隔壁列去。
    # 是否重复 | 票据类型 | 住院号 | 住院日期范围 | 住院天数 | 住院统计
    widths += [18, 10, 14, 26, 10, 10]
    # 间隔 | 左块标签 | 左块数值 | 间隔 | 右块标签 | 右块数值 | 辅助列
    widths += [3, 30, 18, 3, 26, 18, 10]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.column_dimensions[aux_col].hidden = True
    ws.freeze_panes = "A2"

    # ---- 把公式结果写回缓存值（openpyxl 不算公式，详见 _inject_formula_cache）----
    def _col_sum(rs, field):
        """按列求和：跳过空串 / None（解析失败或该票没有这一栏）。"""
        return sum(v for v in (r.get(field) for r in rs)
                   if isinstance(v, (int, float)))

    first_rows = [r for r, fl in zip(rows, aux_flags) if fl == _AUX_FIRST]
    tag_rows = [r for r, fl in zip(rows, aux_flags) if fl == _AUX_TAG]
    first_amount = _col_sum(first_rows, _AMOUNT_FIELD)
    first_deduct = {f: _col_sum(first_rows, f) for f in deduct_fields}
    tag_amount = _col_sum(tag_rows, _AMOUNT_FIELD)
    tag_deduct = {f: _col_sum(tag_rows, f) for f in deduct_fields}

    cache = {}
    # 可赔付金额与公式一样夹到 ≥0：金额缺失时不能算出负数（审计 #9）
    payable = max(0.0, first_amount - sum(first_deduct.values()))
    left_values = ([len(first_rows), first_amount]
                   + [first_deduct[f] for f in deduct_fields]
                   + [payable,
                      inpat_cnt, kept_cnt, total_segs, total_days])
    for i, v in enumerate(left_values):
        cache[f"{stat_vcol}{stat_first_row + i}"] = (
            round(v, 2) if isinstance(v, float) else v, False)
    right_values = [len(tag_rows), tag_amount] + [tag_deduct[f] for f in deduct_fields]
    for i, v in enumerate(right_values):
        cache[f"{dup_vcol}{stat_first_row + i}"] = (
            round(v, 2) if isinstance(v, float) else v, False)
    if last >= 2:                                     # 合计行照旧：明细列全部求和（不剔重）
        total_row_idx = last + 1
        cache[f"{amount_col}{total_row_idx}"] = (
            round(_col_sum(rows, _AMOUNT_FIELD), 2), False)
        for f in deduct_fields:
            cache[f"{col_letter[f]}{total_row_idx}"] = (round(_col_sum(rows, f), 2), False)

    # 明细 sheet 必须在 save **之前**建：openpyxl 的活动 sheet 顺序即写入顺序，
    # 后建也只会追加到末尾，但 save 之后 workbook 已落盘、再改就得重开。
    # ⚠️ _inject_formula_cache 只 patch sheet1.xml，所以第二 sheet 必须是**纯静态值**
    #    （明细里没有任何公式），否则非重算查看器会看到空白。
    if detail:
        if any("_明细" in r for r in rows):
            _write_detail_sheet(wb, rows, _SUMMARY_FILL, _SUMMARY_FONT,
                                _SUMMARY_BORDER, _SUMMARY_CENTER, _MONEY_FMT, log=log)
        else:
            log("  [提示] 未提取到明细数据，跳过「发票明细汇总」sheet。")

    wb.save(out_path)
    _inject_formula_cache(out_path, cache)


def summarize_invoices(pdf_folder: str, log=print, detail=True):
    """汇总 pdf_folder 内（含子目录）的所有 PDF 发票，输出 Excel。

    ``detail=False`` 时**不**生成「发票明细汇总」sheet（也不保留页词表，省内存）。
    返回生成的 Excel 路径；无 PDF 或出错返回 None。
    """
    # ⚠️ 用 os.walk 而不是 glob("**/*.pdf")：glob 会把路径里的 [ ] 当字符类，
    #    文件夹名带方括号（如「2026 发票[1]」）时会静默返回空、汇总被跳过。
    pdf_files = []
    for root_dir, _sub, fnames in os.walk(pdf_folder):
        for fn in fnames:
            if fn.lower().endswith(".pdf") and not fn.startswith("发票汇总_"):
                pdf_files.append(os.path.join(root_dir, fn))
    pdf_files.sort(key=str.lower)

    if not pdf_files:
        log("未找到可汇总的 PDF 文件，跳过汇总。")
        return None

    log(f"开始汇总：找到 {len(pdf_files)} 个 PDF 发票。")
    rows = []
    ok = 0
    for f in pdf_files:
        name = os.path.basename(f)
        # keep_pages：勾了明细就把页词表留着复用，省一次 PDF 解析（一份 15~30 ms）
        fields, err = parse_invoice(f, keep_pages=detail)
        if err:
            log(f"  [跳过] {name}：{err}")
            _bad = {"文件名": name, "交款人": "解析失败"}
            if detail:
                # 解析失败的票也要在明细 sheet 里留一行「无收费明细页」，
                # 否则用户会发现"明明有 8 份票，明细里只有 7 个标题行"
                _bad["_明细"] = []
            rows.append(_bad)
            continue
        row = {"文件名": name}
        # ⚠️ 用「按名字过滤」而不是 `_SUMMARY_BASE_FIELDS[1:]`：切片隐含
        #    「文件名必须永远在第 0 位」，日后谁调整一下列顺序就会静默丢列/多列。
        for fld in ([x for x in _SUMMARY_BASE_FIELDS if x != "文件名"]
                    + list(_SUMMARY_COND_FIELDS)
                    + list(_SUMMARY_HOSP_SRC_FIELDS)):
            v = fields.get(fld)
            row[fld] = v if v is not None else ""
        # 住院区间是**内部键**（date 对象，不能直接进 Excel），写表阶段算天数要用
        row["_住院区间"] = fields.get("_住院区间") or []
        if detail:
            # ⚠️ 明细在这里就提取完，只把**结果**（几十行轻量 dict）挂在 row 上，
            #    不把整份页词表留着：一份票 ~2000 个 word dict，500 份就是几十万对象、
            #    几百 MB。明细行每票才 40 行左右，留着它是 O(行数) 而不是 O(词数)。
            _pages = fields.get("_pages")
            row["_明细"] = _detail_rows(_pages) if _pages is not None else []
            fields.pop("_pages", None)
        rows.append(row)
        ok += 1
        log(f"  [OK] {name}  交款人={fields['交款人']}  "
            f"票据号={fields['票据号码']}  金额={fields['金额合计（小写）']}")

    # 条件列：本批票据至少有一张识别到该类目才输出，一张都没有则整体忽略
    include_cond = tuple(fld for fld in _SUMMARY_COND_FIELDS
                         if any(r.get(fld) not in (None, "") for r in rows))

    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = os.path.join(pdf_folder, f"发票汇总_{ts}.xlsx")
    # ⚠️ 导出失败（表正被 WPS/Excel 打开 → PermissionError、目录只读、磁盘满…）
    #    不能把异常抛回主流程：前面几十张 PDF 的解析就全白做了，而「汇总」只是
    #    可选的附加步骤，PDF 本身早已下载妥当。降级为记日志 + 返回 None。
    try:
        _write_summary_excel(rows, out_path, include_cond=include_cond,
                             detail=detail, log=log)
    except Exception as e:
        log(f"导出汇总表失败：{e}（若文件正被 Excel/WPS 打开，请关闭后重试）")
        return None
    log(f"汇总完成：成功 {ok} / 共 {len(pdf_files)} 个。")
    if include_cond:
        for fld in include_cond:
            n = sum(1 for r in rows if r.get(fld) not in (None, ""))
            log(f"识别到「{fld}」的票据 {n} / {ok} 张，已输出该列及其汇总。")
    else:
        log("本批票据未识别到任何条件类支付栏目，汇总表不输出相应列。")
    log(f"已导出：{out_path}")
    return out_path
