#!/usr/bin/env python3
"""
Monthly Jira % Effort automation starter.

What it does
------------
1. Pulls previous month's completed Jira issues using JQL.
2. Validates labels:
   - missing label
   - multiple labels
   - ambiguous label
   - unmapped label
3. Stops before updating Excel if any issues need review.
4. Builds department effort summary if validation passes.
5. Updates Heather's workbook.
6. Sends notification email.

This is a starter package. Review and test carefully in a safe environment
before pointing it at production files or live email recipients.
"""

from __future__ import annotations

import json
import logging
import smtplib
import ssl
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from email.message import EmailMessage
from pathlib import Path
from typing import Any

import pandas as pd
from jira import JIRA
from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parent
LOG_DIR = ROOT / "logs"
OUTPUT_DIR = ROOT / "output"
LOG_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)

LOG_FILE = LOG_DIR / f"jira_effort_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"


logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler()
    ]
)


@dataclass
class RunContext:
    report_month_start: date
    report_month_end: date
    month_name: str
    month_key: str


def load_json(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def get_previous_month_context(today: date | None = None) -> RunContext:
    today = today or date.today()
    first_of_this_month = today.replace(day=1)
    last_of_previous_month = first_of_this_month - timedelta(days=1)
    first_of_previous_month = last_of_previous_month.replace(day=1)

    return RunContext(
        report_month_start=first_of_previous_month,
        report_month_end=first_of_this_month,
        month_name=first_of_previous_month.strftime("%B %Y"),
        month_key=first_of_previous_month.strftime("%Y-%m"),
    )


def build_jql(project_key: str, context: RunContext) -> str:
    return (
        f'project = {project_key} '
        f'AND issueKey ~ "{project_key}-*" '
        f'AND statusCategory = Done '
        f'AND resolved >= "{context.report_month_start.isoformat()}" '
        f'AND resolved < "{context.report_month_end.isoformat()}" '
        f'ORDER BY created DESC'
    )


def connect_jira(config: dict[str, Any]) -> JIRA:
    jira_cfg = config["jira"]
    auth_mode = jira_cfg.get("auth_mode", "basic").lower()

    options = {"server": jira_cfg["server"]}

    if auth_mode == "basic":
        return JIRA(
            options=options,
            basic_auth=(jira_cfg["email"], jira_cfg["api_token"])
        )

    raise ValueError(f"Unsupported jira auth_mode: {auth_mode}")


def fetch_issues(jira_client: JIRA, jql: str, max_results: int = 1000) -> list[dict[str, Any]]:
    logging.info("Running JQL: %s", jql)
    issues = jira_client.search_issues(jql, maxResults=max_results)

    rows: list[dict[str, Any]] = []
    for issue in issues:
        labels = list(issue.fields.labels or [])
        rows.append(
            {
                "IssueKey": issue.key,
                "Summary": issue.fields.summary,
                "Status": getattr(issue.fields.status, "name", ""),
                "Assignee": getattr(getattr(issue.fields, "assignee", None), "displayName", None),
                "Resolved": getattr(issue.fields, "resolutiondate", None),
                "Labels": labels,
                "IssueURL": None,
            }
        )

    return rows


def classify_issue(labels: list[str], label_map: dict[str, str], ambiguous_labels: list[str]) -> tuple[str | None, str | None, str | None]:
    """
    Returns:
        aligned_label, raw_label, flag_reason
    """
    if len(labels) == 0:
        return None, None, "Missing label"

    if len(labels) > 1:
        return None, ", ".join(labels), "Multiple labels"

    raw_label = labels[0]

    if raw_label in ambiguous_labels:
        return None, raw_label, "Ambiguous label"

    if raw_label not in label_map:
        return None, raw_label, "Unmapped label"

    return label_map[raw_label], raw_label, None


def validate_and_transform(df: pd.DataFrame, config: dict[str, Any]) -> tuple[pd.DataFrame, pd.DataFrame]:
    rules = config["mapping_rules"]
    label_map = load_json(ROOT / rules["label_map_file"])
    ambiguous_labels = rules.get("ambiguous_labels", [])

    aligned_labels = []
    raw_labels = []
    flag_reasons = []

    for labels in df["Labels"]:
        aligned, raw, flag = classify_issue(labels, label_map, ambiguous_labels)
        aligned_labels.append(aligned)
        raw_labels.append(raw)
        flag_reasons.append(flag)

    df = df.copy()
    df["RawLabel"] = raw_labels
    df["AlignedLabel"] = aligned_labels
    df["FlagReason"] = flag_reasons

    flagged = df[df["FlagReason"].notna()].copy()
    clean = df[df["FlagReason"].isna()].copy()

    clean = clean[clean["Status"].str.strip().str.lower() == "done"].copy()

    return clean, flagged


def build_effort_summary(clean_df: pd.DataFrame) -> pd.DataFrame:
    if clean_df.empty:
        raise ValueError("No clean Jira issues were available to summarize.")

    summary = (
        clean_df.groupby("AlignedLabel", dropna=False)
        .size()
        .reset_index(name="WorkItemCount")
        .sort_values("AlignedLabel")
        .reset_index(drop=True)
    )
    total = summary["WorkItemCount"].sum()
    summary["PercentEffort"] = summary["WorkItemCount"] / total
    return summary


def write_review_file(flagged_df: pd.DataFrame, context: RunContext) -> Path:
    review_path = OUTPUT_DIR / f"jira_effort_review_{context.month_key}.xlsx"
    with pd.ExcelWriter(review_path, engine="openpyxl") as writer:
        flagged_df.to_excel(writer, sheet_name="Review Required", index=False)
    logging.warning("Review file created: %s", review_path)
    return review_path


def update_excel_workbook(summary_df: pd.DataFrame, workbook_path: Path, excel_cfg: dict[str, Any], context: RunContext) -> None:
    """
    This function assumes:
    - A target worksheet exists.
    - Column A contains finance department names exactly matching summary_df['AlignedLabel'].
    - Row 1 contains month headers or a known named month key format.

    You will likely customize this once you inspect Heather's workbook.
    """
    sheet_name = excel_cfg["sheet_name"]
    month_header_row = excel_cfg.get("month_header_row", 1)
    department_name_column = excel_cfg.get("department_name_column", 1)
    data_start_row = excel_cfg.get("data_start_row", 2)
    month_header_format = excel_cfg.get("month_header_format", "%b %Y")

    wb = load_workbook(workbook_path)
    ws = wb[sheet_name]

    month_header_value = context.report_month_start.strftime(month_header_format)

    target_col = None
    for col in range(1, ws.max_column + 1):
        cell_value = ws.cell(row=month_header_row, column=col).value
        if str(cell_value).strip() == month_header_value:
            target_col = col
            break

    if target_col is None:
        raise ValueError(
            f'Could not find target month column "{month_header_value}" '
            f'in worksheet "{sheet_name}".'
        )

    summary_lookup = {
        row["AlignedLabel"]: row["PercentEffort"]
        for _, row in summary_df.iterrows()
    }

    updated_departments = set()

    for row in range(data_start_row, ws.max_row + 1):
        dept_name = ws.cell(row=row, column=department_name_column).value
        if dept_name is None:
            continue

        dept_name = str(dept_name).strip()
        if dept_name in summary_lookup:
            ws.cell(row=row, column=target_col).value = float(summary_lookup[dept_name])
            updated_departments.add(dept_name)

    missing_in_workbook = set(summary_lookup.keys()) - updated_departments
    if missing_in_workbook:
        raise ValueError(
            "These mapped departments were not found in the workbook column: "
            + ", ".join(sorted(missing_in_workbook))
        )

    wb.save(workbook_path)
    logging.info("Workbook updated successfully: %s", workbook_path)


def send_email(config: dict[str, Any], subject: str, body: str, attachments: list[Path] | None = None) -> None:
    email_cfg = config["email"]
    msg = EmailMessage()
    msg["From"] = email_cfg["from_address"]
    msg["To"] = ", ".join(email_cfg["to_addresses"])
    if email_cfg.get("cc_addresses"):
        msg["Cc"] = ", ".join(email_cfg["cc_addresses"])
    msg["Subject"] = subject
    msg.set_content(body)

    for attachment in attachments or []:
        with attachment.open("rb") as f:
            data = f.read()
        msg.add_attachment(
            data,
            maintype="application",
            subtype="octet-stream",
            filename=attachment.name
        )

    smtp_host = email_cfg["smtp_host"]
    smtp_port = email_cfg["smtp_port"]
    username = email_cfg["smtp_username"]
    password = email_cfg["smtp_password"]

    context = ssl.create_default_context()
    with smtplib.SMTP(smtp_host, smtp_port) as server:
        server.starttls(context=context)
        server.login(username, password)
        server.send_message(msg)

    logging.info("Notification email sent.")


def main() -> int:
    config = load_json(ROOT / "config.json")
    context = get_previous_month_context()

    logging.info("Starting Jira effort run for %s", context.month_name)

    jira_client = connect_jira(config)
    jql = build_jql(config["jira"]["project_key"], context)
    rows = fetch_issues(jira_client, jql, max_results=config["jira"].get("max_results", 1000))

    if not rows:
        raise ValueError(f"No Jira issues returned for {context.month_name}.")

    raw_df = pd.DataFrame(rows)
    raw_export = OUTPUT_DIR / f"jira_raw_{context.month_key}.xlsx"
    raw_df.to_excel(raw_export, index=False)
    logging.info("Raw extract saved: %s", raw_export)

    clean_df, flagged_df = validate_and_transform(raw_df, config)

    if not flagged_df.empty:
        review_path = write_review_file(flagged_df, context)
        send_email(
            config,
            subject=f"Review needed before Jira % Effort update for {context.month_name}",
            body=(
                f"The Jira % Effort update for {context.month_name} was not applied.\n\n"
                f"{len(flagged_df)} issue(s) need review.\n"
                f"See the attached workbook for missing, ambiguous, or unmapped labels."
            ),
            attachments=[review_path]
        )
        logging.warning("Run stopped due to flagged Jira items.")
        return 1

    summary_df = build_effort_summary(clean_df)
    summary_export = OUTPUT_DIR / f"jira_effort_summary_{context.month_key}.xlsx"
    summary_df.to_excel(summary_export, index=False)
    logging.info("Summary saved: %s", summary_export)

    workbook_path = Path(config["excel"]["workbook_path"])
    update_excel_workbook(summary_df, workbook_path, config["excel"], context)

    send_email(
        config,
        subject=f"Jira % Effort updated for {context.month_name}",
        body=(
            f"The previous month's Jira % Effort data for {context.month_name} "
            f"has been validated and written to the workbook successfully."
        ),
        attachments=[summary_export]
    )

    logging.info("Run completed successfully.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
