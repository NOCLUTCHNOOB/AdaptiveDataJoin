import argparse
import logging
import os
import sys
from pathlib import Path

from dotenv import load_dotenv

from src.cloud import GraphAuthClient, OneDriveUploader
from src.mailer import ReportMailer, extract_authorized_recipients
from src.matcher import StreamingEngine


def configure_logging(log_file: Path) -> None:
    log_file.parent.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)-8s | %(name)s | %(message)s",
        handlers=[
            logging.FileHandler(log_file, encoding="utf-8"),
            logging.StreamHandler(sys.stdout),
        ],
    )


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="AdaptiveDataJoin: Stream-match Excel files and distribute reports."
    )
    parser.add_argument("--file-a", required=True, help="Path to first Excel file")
    parser.add_argument("--file-b", required=True, help="Path to second Excel file")
    parser.add_argument("--key", required=True, help="Reference key column name")
    parser.add_argument(
        "--output",
        default="output/consolidated_report.xlsx",
        help="Path for consolidated output workbook",
    )
    parser.add_argument("--sheet-a", default=None, help="Optional sheet name for File A")
    parser.add_argument("--sheet-b", default=None, help="Optional sheet name for File B")

    # Phase 2 flags
    parser.add_argument(
        "--distribute",
        action="store_true",
        help="Enable Phase 2: upload report to OneDrive and email recipients",
    )
    parser.add_argument(
        "--email-col",
        default="Email",
        help="Column name containing recipient email addresses (used with --distribute)",
    )
    return parser.parse_args()


def main() -> int:
    load_dotenv()
    configure_logging(Path("logs/execution.log"))
    logger = logging.getLogger("AdaptiveDataJoin")
    args = parse_args()

    # --- Phase 1: Local Streaming Match & Report Generation ---
    logger.info("Starting Phase 1 matching for '%s' and '%s'.", args.file_a, args.file_b)
    engine = StreamingEngine()
    match_result = engine.match(
        file_a=args.file_a,
        file_b=args.file_b,
        key_column=args.key,
        output_path=args.output,
        sheet_a=args.sheet_a,
        sheet_b=args.sheet_b,
    )

    logger.info(
        "Phase 1 complete | Smaller input: %s | Unique matched keys: %d | "
        "File_A rows: %d | File_B rows: %d | Saved to: %s",
        match_result.smaller_input,
        match_result.unique_matched_keys,
        match_result.file_a_matched_rows,
        match_result.file_b_matched_rows,
        match_result.output_path,
    )

    if not args.distribute:
        return 0

    if match_result.unique_matched_keys == 0:
        logger.warning("No matching records found. Skipping cloud upload and email.")
        return 0

    # --- Phase 2: OneDrive Upload & Automated Email Distribution ---
    allowed_domains_env = os.getenv("ALLOWED_EMAIL_DOMAINS", "")
    allowed_domains = [d.strip() for d in allowed_domains_env.split(",") if d.strip()]

    recipients, rejected = extract_authorized_recipients(
        report_path=match_result.output_path,
        email_column=args.email_col,
        allowed_domains=allowed_domains or None,
    )
    if rejected:
        logger.warning("Skipped %d invalid/unauthorized emails: %s", len(rejected), rejected)

    if not recipients:
        logger.warning(
            "No valid authorized recipients found in column '%s'. Aborting distribution.",
            args.email_col,
        )
        return 0

    auth = GraphAuthClient(
        client_id=os.getenv("AZURE_CLIENT_ID", ""),
        tenant_id=os.getenv("AZURE_TENANT_ID", "common"),
    )
    token = auth.get_access_token()

    uploader = OneDriveUploader(access_token=token)
    upload_result = uploader.upload_and_share(
        local_file=match_result.output_path,
        remote_folder=os.getenv("ONEDRIVE_FOLDER", "AdaptiveDataJoinReports"),
        link_scope=os.getenv("SHARE_LINK_SCOPE", "organization"),
    )
    logger.info("Share link generated: %s", upload_result.share_link)

    mailer = ReportMailer(access_token=token)
    attempts = mailer.distribute_report_link(
        recipients=recipients,
        share_link=upload_result.share_link,
        report_name=match_result.output_path.name,
    )

    succeeded = sum(1 for a in attempts if a.success)
    failed = len(attempts) - succeeded
    logger.info("Phase 2 complete | Emails sent: %d | Failed: %d", succeeded, failed)
    return 0 if failed == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())