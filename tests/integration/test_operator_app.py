"""Exercise the six-file Streamlit operator flow with the bundled sample profiles."""

import csv
from io import BytesIO, StringIO
from pathlib import Path

from openpyxl import load_workbook
from streamlit.testing.v1 import AppTest

PROJECT_ROOT = Path(__file__).resolve().parents[2]
APP_PATH = PROJECT_ROOT / "src" / "excel_csv_automation" / "app.py"
SAMPLE_FILES = (
    ("01_north.xlsx", "canonical_xlsx"),
    ("02_south.csv", "russian_csv"),
    ("03_east.xlsx", "alias_xlsx"),
    ("04_west.csv", "alias_csv"),
    ("05_center.xlsx", "canonical_xlsx"),
    ("06_port.csv", "canonical_csv"),
)
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def test_six_file_operator_workflow_produces_reconciled_downloads():
    uploads = [
        (
            name,
            (PROJECT_ROOT / "sample_data" / name).read_bytes(),
            XLSX_MIME if name.endswith(".xlsx") else "text/csv",
        )
        for name, _ in SAMPLE_FILES
    ]
    app = AppTest.from_file(str(APP_PATH)).run()
    app.file_uploader[0].set_value(uploads)
    app.run()

    profile_by_widget = {
        f"profile_{index}": f"sample:{profile_id}"
        for index, (_, profile_id) in enumerate(SAMPLE_FILES)
    }
    for selector in app.selectbox:
        if selector.key in profile_by_widget:
            selector.set_value(profile_by_widget[selector.key])
    app.run()

    assert not app.exception
    assert not app.error
    process_button = next(button for button in app.button if button.label == "Обработать пакет")
    assert not process_button.disabled
    process_button.click()
    app.run()

    assert not app.exception
    assert not app.error
    metrics = {metric.label: metric.value for metric in app.metric}
    assert metrics["Строк прочитано"] == "30"
    assert metrics["Принято"] == "18"
    assert metrics["Отклонено"] == "7"
    assert metrics["Дубли"] == "5"
    assert metrics["Итого по принятым строкам"] == "159.53"

    report_bytes = app.session_state["report_xlsx"]
    exceptions_bytes = app.session_state["exceptions_csv"]
    assert isinstance(report_bytes, bytes) and report_bytes.startswith(b"PK")
    assert isinstance(exceptions_bytes, bytes) and exceptions_bytes.startswith(b"\xef\xbb\xbf")
    workbook = load_workbook(BytesIO(report_bytes), read_only=True, data_only=True)
    try:
        assert workbook.sheetnames == ["Cleaned_Data", "Summary", "Exceptions", "Run_Info"]
        assert workbook["Cleaned_Data"].max_row == 19
        assert workbook["Exceptions"].max_row == 13
    finally:
        workbook.close()
    exception_rows = list(csv.reader(StringIO(exceptions_bytes.decode("utf-8-sig"))))
    assert len(exception_rows) == 13

    download_labels = {button.label for button in app.get("download_button")}
    assert download_labels == {
        "Скачать consolidated_sales.xlsx",
        "Скачать exceptions.csv",
    }
