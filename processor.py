"""读取、合并和清洗表格。界面、命令行与报表共用同一条处理流程。"""
from __future__ import annotations

import csv
import io
import math
import operator
import re
from dataclasses import dataclass
from pathlib import Path
from zipfile import ZipFile

import pandas as pd

EXAMPLES = Path(__file__).parent / "examples"
SAMPLES = [EXAMPLES / "销售订单_01.xlsx", EXAMPLES / "销售订单_02.csv"]
MAX_CELLS = 2_000_000
MAX_ROWS = 200_000
MAX_COLS = 500
ID_NAME = re.compile(r"编号|编码|代码|单号|账号|帐号|电话|手机|证件|邮编|身份证|卡号|工号|学号|条码|号码|货号|ID$|(?:^|[_\W])(?i:id|sku|isbn|zip|phone|code)$")
DATE_NAME = re.compile(r"日期|时间|年月|date|time", re.I)
NUMBER = re.compile(r"-?(?:0|[1-9]\d*)(?:\.\d+)?")
MISSING = {"auto": "数值取中位数，文本填“未填写”", "zero": "数值填 0，文本填“未填写”",
           "drop": "删除含空值的行", "keep": "保留空值"}
OPERATORS = {"contains": "包含", "eq": "等于", "ne": "不等于", "gt": "大于", "ge": "大于等于",
             "lt": "小于", "le": "小于等于", "blank": "为空", "present": "不为空"}


class DataError(ValueError):
    """可直接呈现给用户的校验错误。"""


@dataclass
class Batch:
    raw: pd.DataFrame
    sources: list[dict]


@dataclass
class Result:
    batch: Batch
    data: pd.DataFrame
    filled: pd.DataFrame
    duplicates: pd.Series
    metrics: dict
    fields: list[dict]
    rules: list[tuple[str, str]]


def check_size(rows, cols):
    if rows > MAX_ROWS or cols > MAX_COLS or rows * cols > MAX_CELLS:
        raise DataError("请分批处理。每批上限为 20 万行、500 列、200 万个单元格。")


def read_csv(content):
    if content[:2] in (b"\xff\xfe", b"\xfe\xff"):
        text = content.decode("utf-16")
    else:
        try:
            text = content.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = content.decode("gb18030")
    if "\x00" in text:
        raise DataError("文件包含二进制内容，请另存为 UTF-8 CSV。")
    try:
        delimiter = csv.Sniffer().sniff(text[:8192], delimiters=",\t;|").delimiter
    except csv.Error:
        delimiter = ","
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter, strict=True)
    rows = []
    for row in reader:
        if not row or (len(row) == 1 and not row[0].strip()):
            continue
        if rows and len(row) != len(rows[0]):
            raise DataError(f"第 {reader.line_num} 行的列数与表头不一致，请检查分隔符和引号。")
        check_size(len(rows), len(row))
        rows.append(row)
    return pd.DataFrame(rows, dtype=object)


def read_one(name: str, content: bytes):
    ext = Path(name).suffix.lower()
    sheet = ""
    try:
        if ext == ".csv":
            frame = read_csv(content)
        elif ext in (".xlsx", ".xls"):
            if ext == ".xlsx":
                with ZipFile(io.BytesIO(content)) as archive:
                    if sum(x.file_size for x in archive.infolist()) > 180 * 1024**2:
                        raise DataError("解压后的文件超过 180 MB，请拆分工作簿。")
            engine = "openpyxl" if ext == ".xlsx" else "xlrd"
            with pd.ExcelFile(io.BytesIO(content), engine=engine) as book:
                sheet = book.sheet_names[0]
                frame = book.parse(0, header=None, dtype=object, keep_default_na=False,
                                   nrows=MAX_ROWS + 1)
        else:
            raise DataError("仅支持 .xlsx、.xls 和 .csv 文件。")
        if frame.empty:
            raise DataError("文件为空，请检查首张表是否包含表头。")
        check_size(len(frame) - 1, len(frame.columns))
        headers = [str(x).strip() if pd.notna(x) else "" for x in frame.iloc[0]]
        if not all(headers) or len(set(headers)) != len(headers):
            raise DataError("第一行有空白或重复的列名，请先补全并确保列名唯一。")
        if any(len(h) > 32767 for h in headers):
            raise DataError("列名超过 Excel 的 32767 字符上限。")
        frame = frame.iloc[1:].copy()
        frame.columns = headers
        frame = frame.map(lambda x: None if isinstance(x, str) and not x.strip() else x).dropna(how="all")
        for col in frame:
            if frame[col].map(lambda v: isinstance(v, str) and len(v) > 32767).any():
                raise DataError(f"“{col}”有单元格超过 Excel 的 32767 字符上限。")
        return frame, dict(name=name, size=len(content), rows=len(frame), sheet=sheet,
                           columns=headers)
    except DataError as exc:
        raise DataError(f"{name}　{exc}") from exc
    except (UnicodeError, csv.Error) as exc:
        raise DataError(f"{name}　无法解析 CSV，请检查编码或引号，并尝试另存为 UTF-8。") from exc
    except ImportError as exc:
        raise DataError(f"{name}　缺少读取依赖，请重新安装 requirements.txt。") from exc
    except Exception as exc:
        raise DataError(f"{name}　读取失败，请检查文件格式、密码和首张工作表。") from exc


def load_batch(files) -> Batch:
    frames, sources, columns = [], [], set()
    count = 0
    for name, content in files:
        frame, info = read_one(name, content)
        count += len(frame)
        columns.update(frame.columns)
        check_size(count, len(columns))
        frames.append(frame)
        sources.append(info)
    if not count:
        raise DataError("没有可处理的数据，请选择包含表头和数据行的文件。")
    return Batch(pd.concat(frames, ignore_index=True, sort=False), sources)


def as_text(value):
    if pd.isna(value):
        return None
    if hasattr(value, "isoformat"):
        return value.isoformat().replace("T00:00:00", "").replace("T", " ")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def infer(series, name, trim):
    text = series.map(as_text)
    if trim:
        text = text.map(lambda v: v.strip() if isinstance(v, str) else v)
    values = text.dropna()
    if ID_NAME.search(name):
        return text, "标识"
    if values.empty:
        return text, "空列"
    if values.str.fullmatch(r"\d{4}-\d\d-\d\d").all():
        dates = pd.to_datetime(text, format="%Y-%m-%d", errors="coerce")
        if dates.count() == len(values):
            return dates, "日期"
    if DATE_NAME.search(name) or values.str.fullmatch(r"\d{4}[-/]\d{1,2}[-/]\d{1,2}(?: \d\d:\d\d(?::\d\d)?)?").all():
        return text, "日期文本"
    # 以 0 开头的代码、超过 Excel 有效精度的长数字和混合列要保留原文。
    if values.str.fullmatch(NUMBER).all() and values.str.replace(r"[.\-]", "", regex=True).str.len().max() <= 15:
        return pd.to_numeric(text, errors="raise"), "数值"
    if values.str.fullmatch(r"\d+").all():
        return text, "标识"
    return text, "文本"


def filter_mask(series, kind, op, value):
    if op == "blank":
        return series.isna()
    if op == "present":
        return series.notna()
    if not value.strip():
        raise DataError("请输入筛选值。")
    if op == "contains":
        return series.map(as_text).astype("string").str.contains(value, regex=False, case=False, na=False)
    if op not in OPERATORS:
        raise DataError("不支持的筛选方式。")
    if kind == "数值":
        try:
            value = float(value)
            if not math.isfinite(value):
                raise ValueError
        except ValueError as exc:
            raise DataError("请为数值列输入有效数字。") from exc
    elif kind == "日期":
        try:
            value = pd.to_datetime(value, format="%Y-%m-%d", errors="raise")
            if pd.isna(value):
                raise ValueError
        except ValueError as exc:
            raise DataError("请按 YYYY-MM-DD 格式输入日期。") from exc
    return getattr(operator, op)(series, value) & series.notna()


def process(batch: Batch, *, dedupe=True, key="", missing="auto", trim=True,
            filters=(), search="", sort="", descending=False) -> Result:
    raw = batch.raw
    if missing not in MISSING:
        raise DataError("请选择缺失值处理方式。")
    if (key and key not in raw) or (sort and sort not in raw):
        raise DataError("去重或排序列不存在，请重新选择。")
    columns = {}
    kinds = {}
    for name in raw:
        columns[name], kinds[name] = infer(raw[name], name, trim)
    data = pd.DataFrame(columns, index=raw.index)
    dup = data.duplicated(subset=[key] if key else None, keep="first")
    if key:
        dup &= data[key].notna()
    if dedupe:
        data = data.loc[~dup].copy()
    removed = len(raw) - len(data)
    before = data.isna()
    if missing == "drop":
        data = data.dropna()
    elif missing != "keep":
        for name in data:
            if not before[name].any() or (key == name and dedupe):
                continue
            if kinds[name] == "数值":
                value = 0 if missing == "zero" else data[name].median()
                if pd.notna(value):
                    data[name] = data[name].fillna(value)
            elif kinds[name] == "文本":
                data[name] = data[name].fillna("未填写")
    filled = before.loc[data.index] & data.notna()
    filled_count = int(filled.sum().sum())
    cleaned_rows = len(data)
    rules = [("首尾空格", "去除" if trim else "保留"),
             ("重复行", (f"按“{key}”去重" if key else "整行去重") + "，保留首行" if dedupe else "保留"),
             ("缺失值", MISSING[missing])]
    if missing in ("auto", "zero"):
        rules.append(("保留空白", "标识、日期、空列和去重键不补值"))
    for item in filters:
        name, op, value = item["column"], item["op"], item.get("value", "")
        if name not in data or op not in OPERATORS:
            raise DataError("筛选条件无效，请重新选择。")
        data = data.loc[filter_mask(data[name], kinds[name], op, value)]
        rules.append(("筛选", f"{name} {OPERATORS[op]} {value}"))
    if search.strip():
        mask = pd.Series(False, index=data.index)
        for name in data:
            mask |= data[name].map(as_text).astype("string").str.contains(
                search.strip(), case=False, regex=False, na=False)
        data = data.loc[mask]
        rules.append(("全表搜索", search.strip()))
    if sort:
        data = data.sort_values(sort, ascending=not descending, kind="stable", na_position="last")
        rules.append(("排序", f"{sort} {'降序' if descending else '升序'}"))
    filled = filled.loc[data.index]
    fields = []
    for name, kind in kinds.items():
        s = data[name]
        field = dict(name=name, kind=kind, empty=int(s.isna().sum()), count=int(s.count()),
                     unique=int(s.nunique()), filled=int(filled[name].sum()))
        if kind == "数值" and field["count"]:
            nonnull = s.dropna().astype(float)
            field.update(total=float(nonnull.sum()), mean=float(nonnull.mean()),
                         median=float(nonnull.median()), min=float(nonnull.min()), max=float(nonnull.max()))
        fields.append(field)
    metrics = dict(original=len(raw), removed=removed, filled=filled_count,
                   dropped=len(raw) - removed - cleaned_rows, filtered=cleaned_rows - len(data),
                   result=len(data), empty=int(data.isna().sum().sum()))
    return Result(batch, data, filled, dup, metrics, fields, rules)
