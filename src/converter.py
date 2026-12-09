"""商品CSVの整形とエラー分類を行うCLI。"""

import argparse
import csv
import errno
import json
import os
import re
import sys
from collections.abc import Iterable, Iterator, Sequence
from contextlib import suppress
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory, TemporaryFile
from typing import TextIO
from unicodedata import category
from zipfile import ZipFile

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

VERSION = "1.0.0"
EXCEL_MAX_COLUMNS = 16_384
COLUMNS = ("商品ID", "商品名", "価格", "登録日")
ERROR_COLUMNS = ("入力レコード番号", "エラー区分", "エラー理由")
ENCODINGS = ("utf-8", "utf-8-sig", "cp932")
PRICE_PATTERN = re.compile(
    r"(?:[¥￥]([0-9]+|[0-9]{1,3}(?:,[0-9]{3})+)|"
    r"([0-9]+|[0-9]{1,3}(?:,[0-9]{3})+)円?)"
)
DATE_PATTERNS = (
    re.compile(r"([0-9]{4})-([0-9]{2})-([0-9]{2})"),
    re.compile(r"([0-9]{4})/([0-9]{1,2})/([0-9]{1,2})"),
    re.compile(r"([0-9]{4})年([0-9]{1,2})月([0-9]{1,2})日"),
)
CSV_FIELD = r'(?:[^,"\r\n]*|"(?:""|[^"])*")'
CSV_RECORD = re.compile(rf"{CSV_FIELD}(?:,{CSV_FIELD})*(?:\r\n|\r|\n)?")
XML_INVALID = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
CellValue = str | int | date


def unique_json_object(pairs: list[tuple[str, object]]) -> dict[str, object]:
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError(f"設定ファイルのキーが重複している: {key}")
        result[key] = value
    return result


def load_config(path: Path) -> tuple[str, dict[str, str], list[str]]:
    config = json.loads(
        path.read_text(encoding="utf-8-sig"), object_pairs_hook=unique_json_object
    )
    if not isinstance(config, dict):
        raise TypeError("設定ファイルの最上位にはJSONオブジェクトが必要")
    encoding = config.get("input_encoding")
    mapping = config.get("column_mapping")
    order = config.get("output_columns")
    if encoding not in ENCODINGS:
        raise ValueError("input_encodingにはutf-8、utf-8-sig、cp932のいずれかが必要")
    if (
        not isinstance(mapping, dict)
        or any(not key.strip() for key in mapping)
        or any(not isinstance(value, str) for value in mapping.values())
        or sorted(mapping.values()) != sorted(COLUMNS)
    ):
        raise ValueError(
            "column_mappingには4種類の変換後の列を1回ずつ指定する必要がある"
        )
    if (
        not isinstance(order, list)
        or any(not isinstance(value, str) for value in order)
        or sorted(order) != sorted(COLUMNS)
    ):
        raise ValueError("output_columnsには4種類の出力列を1回ずつ指定する必要がある")
    return encoding, mapping, order


def read_records(stream: TextIO) -> Iterator[tuple[int, list[str]]]:
    physical_lines: list[str] = []

    def track_lines() -> Iterator[str]:
        for line in stream:
            physical_lines.append(line)
            yield line

    reader = csv.reader(track_lines(), strict=True)
    record_number = 1
    while True:
        try:
            row = next(reader)
        except StopIteration:
            return
        except csv.Error as error:
            raise ValueError(
                f"CSVのレコード {record_number} を読み込めない: {error}"
            ) from error
        # csv.readerは引用符なしの値に混ざった引用符を許すため、構文も確認する。
        if not CSV_RECORD.fullmatch("".join(physical_lines)):
            raise ValueError(f"CSVのレコード {record_number} に不正な引用符がある")
        physical_lines.clear()
        if row:
            yield record_number, row
            record_number += 1


def normalize_price(value: str) -> int:
    match = PRICE_PATTERN.fullmatch(value)
    if match is None:
        raise ValueError("0以上の整数を指定（桁区切りのカンマと円表記に対応）")
    digits = (match[1] or match[2]).replace(",", "").lstrip("0") or "0"
    if len(digits) > 15:
        raise ValueError("Excelで正確に扱える15桁を超えている")
    return int(digits)


def normalize_date(value: str) -> date:
    for pattern in DATE_PATTERNS:
        match = pattern.fullmatch(value)
        if match is not None:
            try:
                return date(*map(int, match.groups()))
            except ValueError as error:
                raise ValueError("実在しない日付") from error
    raise ValueError("YYYY-MM-DD、YYYY/M/D、YYYY年M月D日のいずれかで指定")


def normalize_row(
    raw: Sequence[str], positions: dict[str, int]
) -> tuple[dict[str, CellValue], list[str]]:
    cleaned: dict[str, CellValue] = {}
    reasons = []
    for column in COLUMNS:
        original = raw[positions[column]]
        value = original.strip()
        if not value:
            reasons.append(f"{column}が空欄")
            continue
        try:
            if column == "価格":
                cleaned[column] = normalize_price(value)
            elif column == "登録日":
                cleaned[column] = normalize_date(value)
            else:
                # stripで消える先頭制御文字も検出する。通常の空白は許容する。
                prefix = original[: original.find(value)]
                if (
                    value[0] in "=+-@＝＋－＠"
                    or category(value[0]) in {"Cc", "Cf"}
                    or any(category(char) == "Cc" for char in prefix)
                    or XML_INVALID.search(value)
                ):
                    raise ValueError(
                        "数式として解釈される可能性がある文字、または制御文字を含む"
                    )
                cleaned[column] = value
        except ValueError as error:
            reasons.append(f"{column}: {error}")
    return cleaned, reasons


def classify(
    records: Iterator[tuple[int, list[str]]], mapping: dict[str, str]
) -> tuple[
    list[str], list[dict[str, CellValue]], list[list[CellValue]], dict[str, int]
]:
    _, header = next(records, (1, []))
    if not header or any(not label.strip() for label in header):
        raise ValueError("CSVヘッダーがないか、空欄の列名がある")
    if len(set(header)) != len(header):
        raise ValueError("CSVヘッダーに重複する列名がある")
    missing = mapping.keys() - set(header)
    if missing:
        raise ValueError(f"CSVに必須列がない: {', '.join(sorted(missing))}")

    positions = {target: header.index(source) for source, target in mapping.items()}
    seen: set[CellValue] = set()
    valid = []
    errors = []
    duplicates = 0
    for number, raw in records:
        if len(raw) != len(header):
            raise ValueError(
                f"CSVのレコード {number} の列数が不一致（期待 {len(header)}、実際 {len(raw)}）"
            )
        cleaned, reasons = normalize_row(raw, positions)
        if reasons:
            errors.append([*raw, number, "不正", " / ".join(reasons)])
            continue
        product_id = cleaned["商品ID"]
        if product_id in seen:
            errors.append(
                [*raw, number, "重複", "先に正常と判定したレコードと商品IDが同じ"]
            )
            duplicates += 1
            continue
        seen.add(product_id)
        valid.append(cleaned)

    summary = {
        "input_rows": len(valid) + len(errors),
        "success_rows": len(valid),
        "duplicate_rows": duplicates,
        "invalid_rows": len(errors) - duplicates,
        "error_rows": len(errors),
    }
    return header, valid, errors, summary


def excel_text(value: str, title: str, row: int) -> str:
    # OOXMLの文字列エスケープで、XML本文に直接書けない文字も保存する。
    value = re.sub(r"_(?=x[0-9a-fA-F]{4}_)", "_x005F_", value)
    value = XML_INVALID.sub(lambda match: f"_x{ord(match[0]):04X}_", value)
    if len(value.encode("utf-16-le")) // 2 > 32767:
        raise ValueError(f"{title}の行 {row} にExcelの文字数上限を超える値がある")
    return value


def write_excel(
    path: Path, title: str, headers: Sequence[str], rows: Iterable[Sequence[CellValue]]
) -> None:
    if len(headers) > EXCEL_MAX_COLUMNS:
        raise ValueError(
            f"{title}の列数 {len(headers)} がExcelの上限 {EXCEL_MAX_COLUMNS} を超えている"
        )

    workbook = Workbook(iso_dates=True)
    sheet = workbook.active
    sheet.title = title
    has_cr = any("\r" in value for value in headers)
    for column, value in enumerate(headers, start=1):
        cell = sheet.cell(1, column, excel_text(value, title, 1))
        cell.data_type = "s"
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="24566A")
    for row_number, row in enumerate(rows, start=2):
        for column, value in enumerate(row, start=1):
            if isinstance(value, str):
                has_cr |= "\r" in value
                value = excel_text(value, title, row_number)
            cell = sheet.cell(row_number, column, value)
            if isinstance(value, str):
                cell.data_type = "s"
            elif isinstance(value, date):
                cell.number_format = "yyyy-mm-dd"
    for column, label in enumerate(headers, start=1):
        width = 60 if label == "エラー理由" else 24
        sheet.column_dimensions[get_column_letter(column)].width = width
    sheet.auto_filter.ref = sheet.dimensions
    sheet.freeze_panes = "A2"
    if not has_cr:
        workbook.save(path)
        return

    # et_xmlfileは本文にCRをそのまま書く。文字参照にするとXMLの改行正規化を避けられる。
    # 参照に変えるのは生のCRのみ。既にエスケープされた文字列やLFはそのまま残す。
    with TemporaryFile(dir=path.parent) as raw:
        workbook.save(raw)
        with ZipFile(raw) as original, ZipFile(path, "w") as fixed:
            for entry in original.infolist():
                data = original.read(entry)
                if entry.filename == "xl/worksheets/sheet1.xml":
                    data = data.replace(b"\r", b"&#13;")
                fixed.writestr(entry, data)


def error_headers(header: list[str]) -> list[str]:
    used = set(header)
    labels = []
    for label in ERROR_COLUMNS:
        while label in used:
            label = f"処理_{label}"
        labels.append(label)
        used.add(label)
    return [*header, *labels]


def convert(input_path: Path, config_path: Path, output_dir: Path) -> dict[str, int]:
    encoding, mapping, order = load_config(config_path)
    with input_path.open(encoding=encoding, newline="") as stream:
        header, valid, errors, summary = classify(read_records(stream), mapping)

    output_dir.mkdir(parents=True, exist_ok=True)
    if any(output_dir.iterdir()):
        raise ValueError(f"出力先には新規または空のディレクトリを指定: {output_dir}")

    with TemporaryDirectory(prefix=".conversion-", dir=output_dir) as staging:
        temporary = Path(staging)
        frame = pd.DataFrame(valid, columns=order)
        frame.to_csv(
            temporary / "output.csv",
            index=False,
            encoding="utf-8-sig",
            lineterminator="\r\n",
        )
        write_excel(
            temporary / "output.xlsx",
            "正常データ",
            order,
            frame.itertuples(index=False, name=None),
        )
        write_excel(
            temporary / "errors.xlsx", "異常データ", error_headers(header), errors
        )
        (temporary / "summary.json").write_text(
            json.dumps(summary, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
        )

        if any(entry.name != temporary.name for entry in output_dir.iterdir()):
            raise ValueError(f"処理中に出力先の内容が変わった: {output_dir}")
        attempted = []
        complete = False
        try:
            for source in sorted(temporary.iterdir()):
                target = output_dir / source.name
                # os.linkが成功した直後に中断される場合も、この組を確認する。
                attempted.append((source, target))
                os.link(source, target)
            complete = True
        except OSError as error:
            if error.errno in {errno.ENOSYS, errno.ENOTSUP, errno.EOPNOTSUPP}:
                raise ValueError(
                    f"出力先 {output_dir} ではハードリンクを使用できない。"
                    "ハードリンク対応の別の出力先を指定して再実行してほしい"
                ) from error
            raise
        finally:
            if not complete:
                for source, target in attempted:
                    # 別の処理が先に作ったファイルやシンボリックリンクは削除しない。
                    with suppress(FileNotFoundError):
                        if os.path.samestat(source.stat(), target.lstat()):
                            target.unlink()
    return summary


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="商品CSVを整形し、正常データと異常データを出力する"
    )
    parser.add_argument("--version", action="version", version=VERSION)
    parser.add_argument("--input", required=True, type=Path, help="入力CSV")
    parser.add_argument("--config", required=True, type=Path, help="JSON設定ファイル")
    parser.add_argument(
        "--output-dir", required=True, type=Path, help="新規または空の出力先"
    )
    args = parser.parse_args(argv)
    try:
        summary = convert(args.input, args.config, args.output_dir)
    except UnicodeDecodeError as error:
        print(
            f"処理エラー: 設定または入力CSVの文字コードを確認: {error}", file=sys.stderr
        )
        return 1
    except (TypeError, ValueError, OSError) as error:
        print(f"処理エラー: {error}", file=sys.stderr)
        return 1
    print(
        f"入力 {summary['input_rows']}件 / 正常 {summary['success_rows']}件 / "
        f"重複 {summary['duplicate_rows']}件 / 不正 {summary['invalid_rows']}件 / "
        f"エラー合計 {summary['error_rows']}件"
    )
    print(f"出力先: {args.output_dir.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
