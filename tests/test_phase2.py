from pathlib import Path
from unittest.mock import MagicMock, patch

from openpyxl import Workbook

from src.cloud import OneDriveUploader
from src.mailer import ReportMailer, extract_authorized_recipients


def test_extract_authorized_recipients_filters_invalid_duplicates_and_domains(tmp_path: Path):
    report = tmp_path / "report.xlsx"
    wb = Workbook()
    ws_a = wb.active
    ws_a.title = "File_A_Matches"
    ws_a.append(["RefNo", "Email"])
    ws_a.append([351, "Alice@Company.com"])
    ws_a.append([351, "alice@company.com; bob@company.com"])
    ws_a.append([352, "not-an-email"])
    ws_a.append([353, "outsider@gmail.com"])
    wb.save(report)
    wb.close()

    authorized, rejected = extract_authorized_recipients(
        report_path=report,
        email_column="Email",
        allowed_domains=["company.com"],
    )

    assert authorized == ["alice@company.com", "bob@company.com"]
    assert len(rejected) == 2
    assert any("invalid syntax" in r for r in rejected)
    assert any("unauthorized" in r for r in rejected)


@patch("src.cloud.requests.post")
@patch("src.cloud.requests.put")
def test_onedrive_simple_upload_and_share(mock_put, mock_post, tmp_path: Path):
    dummy = tmp_path / "report.xlsx"
    dummy.write_bytes(b"fake-xlsx-content")

    mock_put.return_value = MagicMock(
        status_code=201,
        json=lambda: {"id": "item-123", "webUrl": "https://onedrive.live.com/item-123"},
    )
    mock_post.return_value = MagicMock(
        status_code=200,
        json=lambda: {"link": {"webUrl": "https://1drv.ms/x/s!example"}},
    )

    uploader = OneDriveUploader(access_token="fake-token")
    res = uploader.upload_and_share(dummy, remote_folder="Reports", link_scope="organization")

    assert res.item_id == "item-123"
    assert res.share_link == "https://1drv.ms/x/s!example"
    mock_put.assert_called_once()
    mock_post.assert_called_once()


@patch("src.mailer.requests.post")
def test_mailer_records_delivery_attempts(mock_post):
    mock_post.return_value = MagicMock(status_code=202)

    mailer = ReportMailer(access_token="fake-token")
    attempts = mailer.distribute_report_link(
        recipients=["a@company.com", "b@company.com"],
        share_link="https://1drv.ms/x/s!example",
        report_name="report.xlsx",
    )

    assert len(attempts) == 2
    assert all(a.success for a in attempts)
    assert mock_post.call_count == 2