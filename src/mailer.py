import logging
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Optional

import requests
from openpyxl import load_workbook

from src.cloud import GRAPH_BASE_URL

logger = logging.getLogger(__name__)

EMAIL_REGEX = re.compile(r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$")


@dataclass(frozen=True)
class DeliveryAttempt:
    recipient: str
    success: bool
    error: Optional[str] = None


def is_valid_email(address: str) -> bool:
    return bool(EMAIL_REGEX.match(address))


def extract_authorized_recipients(
    report_path: str | Path,
    email_column: str,
    allowed_domains: Optional[Iterable[str]] = None,
    allowed_emails: Optional[Iterable[str]] = None,
) -> tuple[list[str], list[str]]:
    """
    Stream matched worksheets to extract unique, valid, and authorized emails.
    Returns (authorized_recipients, rejected_entries).
    """
    path = Path(report_path)
    domain_allowlist = {
        d.strip().lower().lstrip("@") for d in (allowed_domains or []) if d.strip()
    }
    email_allowlist = {e.strip().lower() for e in (allowed_emails or []) if e.strip()}

    seen: set[str] = set()
    authorized: list[str] = []
    rejected: list[str] = []
    target_col = email_column.strip()

    wb = load_workbook(filename=path, read_only=True, data_only=True)
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            rows = ws.iter_rows(values_only=True)
            header_row = next(rows, None)
            if not header_row:
                continue

            headers = ["" if c is None else str(c).strip() for c in header_row]
            if target_col not in headers:
                continue

            email_idx = headers.index(target_col)
            for row in rows:
                if email_idx >= len(row) or row[email_idx] is None:
                    continue

                # Support cells containing multiple comma/semicolon-separated addresses
                raw_entries = re.split(r"[;,]", str(row[email_idx]))
                for entry in raw_entries:
                    candidate = entry.strip().lower()
                    if not candidate or candidate in seen:
                        continue
                    seen.add(candidate)

                    if not is_valid_email(candidate):
                        rejected.append(f"{candidate} (invalid syntax)")
                        continue

                    if domain_allowlist or email_allowlist:
                        domain = candidate.split("@", 1)[1]
                        if (
                            candidate not in email_allowlist
                            and domain not in domain_allowlist
                        ):
                            rejected.append(f"{candidate} (unauthorized)")
                            continue

                    authorized.append(candidate)
    finally:
        wb.close()

    return authorized, rejected


class ReportMailer:
    """Sends consolidated report sharing links via Microsoft Graph."""

    def __init__(self, access_token: str, timeout: int = 30) -> None:
        self._headers = {
            "Authorization": f"Bearer {access_token}",
            "Content-Type": "application/json",
        }
        self._timeout = timeout

    def distribute_report_link(
        self,
        recipients: Iterable[str],
        share_link: str,
        report_name: str,
        subject: Optional[str] = None,
    ) -> list[DeliveryAttempt]:
        email_subject = subject or f"Consolidated Matching Report: {report_name}"
        html_body = (
            f"<p>Hello,</p>"
            f"<p>Your consolidated data matching report (<strong>{report_name}</strong>) "
            f"is ready.</p>"
            f'<p><a href="{share_link}">Open Report on OneDrive</a></p>'
            f"<p>Regards,<br>AdaptiveDataJoin Automation</p>"
        )

        results: list[DeliveryAttempt] = []
        url = f"{GRAPH_BASE_URL}/me/sendMail"

        for recipient in recipients:
            payload = {
                "message": {
                    "subject": email_subject,
                    "body": {"contentType": "HTML", "content": html_body},
                    "toRecipients": [{"emailAddress": {"address": recipient}}],
                },
                "saveToSentItems": True,
            }
            try:
                response = requests.post(
                    url, headers=self._headers, json=payload, timeout=self._timeout
                )
                response.raise_for_status()
                logger.info("Sent report link to %s", recipient)
                results.append(DeliveryAttempt(recipient=recipient, success=True))
            except requests.RequestException as exc:
                logger.error("Failed to send email to %s: %s", recipient, exc)
                results.append(
                    DeliveryAttempt(recipient=recipient, success=False, error=str(exc))
                )

        return results