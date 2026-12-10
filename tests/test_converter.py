import csv
import errno
import json
import subprocess
import sys
from datetime import date
from pathlib import Path

import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "src" / "converter.py"
CONFIG = ROOT / "config.json"
HEADER = ["商品番号", "商品", "価格", "登録日"]
COLUMNS = ("商品ID", "商品名", "価格", "登録日")


def write_input(path, rows, *, header=HEADER, encoding="utf-8-sig"):
    with path.open("w", encoding=encoding, newline="") as stream:
        writer = csv.writer(stream)
        writer.writerow(header)
        writer.writerows(rows)


def run(input_path, config, output, *, cwd=None):
    return subprocess.run(
        [
            sys.executable,
            SCRIPT,
            "--input",
            input_path,
            "--config",
            config,
            "--output-dir",
            output,
        ],
        cwd=cwd,
        capture_output=True,
        text=True,
        check=False,
    )


def read_csv(path):
    assert path.read_bytes().startswith(b"\xef\xbb\xbf")
    with path.open(encoding="utf-8-sig", newline="") as stream:
        return list(csv.reader(stream))


def read_summary(output):
    summary = json.loads((output / "summary.json").read_text(encoding="utf-8"))
    assert summary["input_rows"] == (
        summary["success_rows"] + summary["duplicate_rows"] + summary["invalid_rows"]
    )
    assert summary["error_rows"] == summary["duplicate_rows"] + summary["invalid_rows"]
    return summary


@pytest.mark.parametrize(
    "encoding,price", [("utf-8", "¥500"), ("utf-8-sig", "¥500"), ("cp932", "￥500")]
)
def test_encodings_mapping_and_cell_types(tmp_path, encoding, price):
    source = tmp_path / "input.csv"
    config = tmp_path / "config.json"
    output = tmp_path / "output"
    order = ["登録日", "価格", "商品名", "商品ID"]
    config.write_text(
        json.dumps(
            {
                "input_encoding": encoding,
                "column_mapping": dict(zip(["SKU", "名称", "単価", "日付"], COLUMNS)),
                "output_columns": order,
            }
        ),
        encoding="utf-8",
    )
    write_input(
        source,
        [
            [" 001 ", ' 商品A,"セット"\n限定 ', price, "2024年2月29日"],
            ["NA", "NA", "0", "2025/1/5"],
        ],
        header=["SKU", "名称", "単価", "日付"],
        encoding=encoding,
    )
    original = source.read_bytes()
    output.mkdir()
    result = run(source, config, output)
    assert result.returncode == 0, result.stderr
    assert "正常 2件" in result.stdout
    assert str(output) in result.stdout
    assert source.read_bytes() == original
    assert read_csv(output / "output.csv") == [
        order,
        ["2024-02-29", "500", '商品A,"セット"\n限定', "001"],
        ["2025-01-05", "0", "NA", "NA"],
    ]
    workbook = load_workbook(output / "output.xlsx")
    sheet = workbook.active
    cells = sheet[2]
    assert [cell.data_type for cell in cells] == ["d", "n", "s", "s"]
    assert cells[0].value == date(2024, 2, 29)
    assert cells[0].number_format == "yyyy-mm-dd"
    assert cells[-1].value == "001"
    assert sheet.freeze_panes == "A2"
    assert sheet.auto_filter.ref == "A1:D3"
    workbook.close()
    workbook = load_workbook(output / "errors.xlsx")
    assert list(workbook.active.values) == [
        ("SKU", "名称", "単価", "日付", "入力レコード番号", "エラー区分", "エラー理由")
    ]
    workbook.close()
    assert read_summary(output)["error_rows"] == 0


def test_validation_deduplication_and_formula_safety(tmp_path):
    source = tmp_path / "input.csv"
    output = tmp_path / "output"
    rows = [
        ["A", " 不正 ", "-1", "2025-02-29"],
        [" A ", ' 商品,\n"限定" ', "1,200円", "2024-02-29"],
        ["A", "重複候補", "1.2", "2024-02-29"],
        ["A", " 重複 ", "0", "2024-02-29"],
        ["a", "別の商品", "999999999999999", "2024-02-29"],
        [],
        ["", "", "", ""],
        ["B", "桁区切り", "12,34", "2024-02-29"],
        ["C", "桁数", "1000000000000000", "2024-02-29"],
        ["D", "日付", "500", "2/29"],
        ["E", "日付", "500", "2024-2-29"],
        ["=1+1", " +式 ", "500", "2024-02-29"],
        ["-式", "@式", "500", "2024-02-29"],
        ["G", "\t式", "500", "2024-02-29"],
        ["H", "\u200b式", "500", "2024-02-29"],
        ["I", "文字列", "価格なし", "2024-02-29"],
    ]
    write_input(source, rows)
    result = run(source, CONFIG, output)
    assert result.returncode == 0, result.stderr
    assert read_csv(output / "output.csv") == [
        list(COLUMNS),
        ["A", '商品,\n"限定"', "1200", "2024-02-29"],
        ["a", "別の商品", "999999999999999", "2024-02-29"],
    ]
    assert read_summary(output) == {
        "input_rows": 15,
        "success_rows": 2,
        "duplicate_rows": 1,
        "invalid_rows": 12,
        "error_rows": 13,
    }
    workbook = load_workbook(output / "errors.xlsx")
    sheet = workbook.active
    errors = {row[4].value: row for row in list(sheet.rows)[1:]}
    assert list(errors) == [2, 4, 5, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16]
    assert errors[2][1].value == " 不正 "
    assert "価格" in errors[2][6].value and "登録日" in errors[2][6].value
    assert errors[4][5].value == "不正"
    assert errors[5][5].value == "重複"
    assert all(f"{column}が空欄" in errors[7][6].value for column in COLUMNS)
    for record in (12, 13, 14, 15):
        for index in (0, 1):
            cell = errors[record][index]
            assert cell.data_type == "s"
            assert cell.value == [row for row in rows if row][record - 2][index]
    assert not any(cell.data_type == "f" for row in sheet.rows for cell in row)
    workbook.close()


@pytest.mark.parametrize(
    "content,message",
    [
        ("商品番号,商品,価格\n", "必須列"),
        ("商品番号,商品,価格,登録日,商品\n", "重複する列名"),
        ('商品番号,商品,価格,登録日\n001,"未終了\n', "レコード 2"),
        ('商品番号,商品,価格,登録日\n001,壊"れ,100,2025-01-01\n', "不正な引用符"),
        ("商品番号,商品,価格,登録日\n001,商品,100\n", "列数が不一致"),
        ("商品番号,商品,価格,登録日\n001,商品,100,2025-01-01,余分\n", "列数が不一致"),
    ],
)
def test_bad_csv(tmp_path, content, message):
    source = tmp_path / "input.csv"
    source.write_text(content, encoding="utf-8")
    output = tmp_path / "output"
    result = run(source, CONFIG, output)
    assert result.returncode != 0
    assert message in result.stderr
    assert not result.stdout
    assert not output.exists()


@pytest.mark.parametrize(
    "replacement,message",
    [
        ({"input_encoding": None}, "input_encoding"),
        ({"input_encoding": "latin-1"}, "input_encoding"),
        ({"column_mapping": {"商品番号": "商品ID"}}, "column_mapping"),
        ({"column_mapping": dict.fromkeys(HEADER, "商品ID")}, "column_mapping"),
        ({"output_columns": ["商品ID", "商品ID", "価格", "登録日"]}, "output_columns"),
        ({"output_columns": ["商品ID", "商品名", "価格", "別の列"]}, "output_columns"),
    ],
)
def test_invalid_configuration(tmp_path, replacement, message):
    config = tmp_path / "config.json"
    config.write_text(
        json.dumps(json.loads(CONFIG.read_text(encoding="utf-8")) | replacement),
        encoding="utf-8",
    )
    result = run(tmp_path / "missing.csv", config, tmp_path / "output")
    assert result.returncode != 0
    assert message in result.stderr


def test_missing_files_duplicate_config_keys_and_encoding(tmp_path):
    source = tmp_path / "input.csv"
    config = tmp_path / "config.json"
    output = tmp_path / "output"
    assert run(source, CONFIG, output).returncode != 0
    assert run(source, config, output).returncode != 0
    config.write_text(
        '{"input_encoding":"utf-8","input_encoding":"cp932"}', encoding="utf-8"
    )
    assert "キーが重複" in run(source, config, output).stderr
    write_input(source, [["001", "商品", "￥500", "2025-01-01"]], encoding="cp932")
    result = run(source, CONFIG, output)
    assert result.returncode != 0
    assert "文字コード" in result.stderr
    assert not output.exists()


def test_existing_output_and_failed_generation_preserve_files(tmp_path):
    source = tmp_path / "input.csv"
    config = tmp_path / "config.json"
    config.write_bytes(CONFIG.read_bytes())
    write_input(source, [["001", "商品", "100", "2025-01-01"]])
    originals = {path: path.read_bytes() for path in (source, config)}
    for destination in (tmp_path, source, config):
        result = run(source, config, destination)
        assert result.returncode != 0
        assert not result.stdout
    assert {path: path.read_bytes() for path in originals} == originals
    output = tmp_path / "output"
    write_input(source, [["001", "長" * 32768, "100", "2025-01-01"]])
    result = run(source, config, output)
    assert result.returncode != 0
    assert "文字数上限" in result.stderr
    assert not list(output.iterdir())


def test_sample_integration(tmp_path):
    output = tmp_path / "output"
    result = run(ROOT / "samples" / "input.csv", CONFIG, "output", cwd=tmp_path)
    assert result.returncode == 0, result.stderr
    assert read_summary(output) == {
        "input_rows": 1000,
        "success_rows": 900,
        "duplicate_rows": 60,
        "invalid_rows": 40,
        "error_rows": 100,
    }
    csv_rows = read_csv(output / "output.csv")
    assert len(csv_rows) == 901
    assert len({row[0] for row in csv_rows[1:]}) == 900
    assert csv_rows[1] == ["00001", "商品サンプル 001", "1200", "2025-01-05"]
    workbook = load_workbook(output / "output.xlsx", read_only=True)
    assert workbook.active.max_row == 901
    assert next(workbook.active.values) == COLUMNS
    workbook.close()
    workbook = load_workbook(output / "errors.xlsx", read_only=True)
    errors = list(workbook.active.values)[1:]
    assert len(errors) == 100
    assert errors[0][:6] == (
        "00001",
        "重複サンプル 001",
        "700",
        "2025-04-01",
        902,
        "重複",
    )
    assert sum(row[5] == "重複" for row in errors) == 60
    assert sum(row[5] == "不正" for row in errors) == 40
    workbook.close()


def test_control_characters_and_all_invalid_output(tmp_path):
    source = tmp_path / "input.csv"
    output = tmp_path / "output"
    write_input(
        source,
        [["001", "\x00本文_x0041_", "100", "2025-01-01"]],
        header=["商品番号", "商品", "価格", "登録日"],
    )
    result = run(source, CONFIG, output)
    assert result.returncode == 0, result.stderr
    assert read_csv(output / "output.csv") == [list(COLUMNS)]
    assert read_summary(output)["invalid_rows"] == 1
    workbook = load_workbook(output / "output.xlsx")
    assert list(workbook.active.values) == [COLUMNS]
    workbook.close()
    workbook = load_workbook(output / "errors.xlsx")
    cell = workbook.active["B2"]
    assert cell.data_type == "s"
    assert cell.value == "_x0000_本文_x005F_x0041_"
    workbook.close()


def test_excel_preserves_mixed_line_endings_and_literal_escapes(tmp_path):
    source = tmp_path / "input.csv"
    output = tmp_path / "output"
    name = 'A\rB\r\nC\nD & < > " &#13; _x000D_'
    write_input(
        source, [["001", name, "100", "2025-01-01"], ["002", name, "-1", "2025-01-01"]]
    )
    result = run(source, CONFIG, output)
    assert result.returncode == 0, result.stderr
    assert read_csv(output / "output.csv")[1][1] == name

    # リテラルのOOXMLエスケープは、Excel向けの既存の表現を維持する。
    expected = name.replace("_x000D_", "_x005F_x000D_")
    for filename in ("output.xlsx", "errors.xlsx"):
        workbook = load_workbook(output / filename)
        cells = workbook.active[2]
        assert cells[1].value == expected
        assert cells[1].data_type == "s"
        if filename == "output.xlsx":
            assert [cell.data_type for cell in cells] == ["s", "s", "n", "d"]
            assert cells[2].value == 100
            assert cells[3].value == date(2025, 1, 1)
            assert cells[3].number_format == "yyyy-mm-dd"
        workbook.close()


def test_fullwidth_formula_prefixes_are_rejected_in_both_text_columns(tmp_path):
    source = tmp_path / "input.csv"
    output = tmp_path / "output"
    rows = [["001", "内側の＝記号", "100", "2025-01-01"]]
    for index, prefix in enumerate("＝＋－＠", 2):
        raw = f"　{prefix}1＋1 "
        rows.extend(
            [[raw, "商品", "100", "2025-01-01"], [str(index), raw, "100", "2025-01-01"]]
        )
    write_input(source, rows)
    result = run(source, CONFIG, output)
    assert result.returncode == 0, result.stderr
    assert read_csv(output / "output.csv") == [list(COLUMNS), rows[0]]
    assert read_summary(output)["invalid_rows"] == 8
    workbook = load_workbook(output / "errors.xlsx")
    for cells, raw in zip(list(workbook.active.rows)[1:], rows[1:], strict=True):
        assert [cell.value for cell in cells[:4]] == raw
        assert [cell.data_type for cell in cells[:4]] == ["s"] * 4
    workbook.close()


@pytest.mark.parametrize("column_count", [16_384, 16_385])
def test_excel_column_limit_includes_error_metadata(tmp_path, column_count):
    source = tmp_path / "input.csv"
    output = tmp_path / "output"
    header = HEADER + [f"追加列{i}" for i in range(column_count - len(HEADER) - 3)]
    write_input(source, [], header=header)
    result = run(source, CONFIG, output)
    if column_count == 16_384:
        assert result.returncode == 0, result.stderr
        workbook = load_workbook(output / "errors.xlsx", read_only=True)
        assert workbook.active.max_column == 16_384
        assert workbook.active["XFD1"].value == "エラー理由"
        workbook.close()
    else:
        assert result.returncode != 0
        assert "16384" in result.stderr and "16385" in result.stderr
        assert not result.stdout
        assert not output.exists() or not list(output.iterdir())


@pytest.mark.parametrize(
    "failure", ["io", "before_link", "after_link", "collision", "unsupported"]
)
def test_publication_failure_rolls_back_only_own_files(
    tmp_path, monkeypatch, capsys, failure
):
    monkeypatch.syspath_prepend(str(ROOT))
    from src import converter

    source = tmp_path / "input.csv"
    output = tmp_path / "output"
    write_input(source, [["001", "商品", "100", "2025-01-01"]])
    originals = source.read_bytes(), CONFIG.read_bytes()
    original_link = converter.os.link
    calls = []

    def fail_second_link(staged, target):
        calls.append(target)
        if len(calls) == 1:
            return original_link(staged, target)
        if failure == "collision":
            target.write_text("別の処理のファイル", encoding="utf-8")
            return original_link(staged, target)
        if failure == "io":
            raise OSError(errno.EIO, "I/O failure")
        if failure == "unsupported":
            raise OSError(errno.EOPNOTSUPP, "operation not supported")
        if failure == "after_link":
            original_link(staged, target)
        raise KeyboardInterrupt

    monkeypatch.setattr(converter.os, "link", fail_second_link)
    if failure in {"before_link", "after_link"}:
        with pytest.raises(KeyboardInterrupt):
            converter.convert(source, CONFIG, output)
    else:
        assert (
            converter.main(
                [
                    "--input",
                    str(source),
                    "--config",
                    str(CONFIG),
                    "--output-dir",
                    str(output),
                ]
            )
            == 1
        )
        captured = capsys.readouterr()
        assert not captured.out
        if failure == "unsupported":
            assert "ハードリンク" in captured.err and "別の出力先" in captured.err
        else:
            assert "ハードリンク" not in captured.err
        if failure == "io":
            assert "I/O failure" in captured.err
    assert len(calls) == 2
    if failure == "collision":
        assert list(output.iterdir()) == [calls[-1]]
        assert calls[-1].read_text(encoding="utf-8") == "別の処理のファイル"
    else:
        assert not list(output.iterdir())
    assert (source.read_bytes(), CONFIG.read_bytes()) == originals
