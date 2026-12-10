import codecs

import openpyxl
import pandas as pd
import pytest
import requests
from bs4 import BeautifulSoup
from pandas.testing import assert_frame_equal


@pytest.fixture
def sales():
    return pd.DataFrame(
        {"商品": ["りんご", "みかん", "りんご"], "売上": [120, 80, 150]}
    )


@pytest.mark.parametrize("encoding", ["utf-8", "utf-8-sig", "cp932"])
def test_csv_round_trip(tmp_path, sales, encoding):
    path = tmp_path / "売上.csv"
    sales.to_csv(path, index=False, encoding=encoding)

    raw = path.read_bytes()
    assert raw.startswith(codecs.BOM_UTF8) == (encoding == "utf-8-sig")
    assert "りんご".encode(encoding.removesuffix("-sig")) in raw
    assert_frame_equal(pd.read_csv(path, encoding=encoding), sales)


def test_excel_round_trip(tmp_path, sales):
    path = tmp_path / "売上.xlsx"
    sales.to_excel(path, sheet_name="売上", index=False, engine="openpyxl")

    workbook = openpyxl.load_workbook(path, read_only=True)
    try:
        assert workbook.sheetnames == ["売上"]
        assert workbook["売上"]["A2"].value == "りんご"
    finally:
        workbook.close()

    assert_frame_equal(pd.read_excel(path, sheet_name="売上", engine="openpyxl"), sales)


def test_sales_totals(sales):
    totals = sales.groupby("商品")["売上"].sum()

    assert totals.to_dict() == {"りんご": 270, "みかん": 80}


def test_prepare_request_and_parse_html():
    request = requests.Request(
        "GET", "https://example.com/search", params={"q": "りんご"}
    ).prepare()
    assert request.path_url == "/search?q=%E3%82%8A%E3%82%93%E3%81%94"

    soup = BeautifulSoup('<p class="result">りんご</p>', "html.parser")
    assert soup.select_one(".result").get_text() == "りんご"
