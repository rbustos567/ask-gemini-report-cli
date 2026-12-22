import argparse
import html
import json
import logging
import mimetypes
import os
import smtplib
import sys
import csv
import tempfile
import openpyxl
import markdown
from email.message import EmailMessage
from pathlib import Path
from google import genai
from datetime import datetime
from weasyprint import CSS, HTML

PDF_STYLESHEET = """
@page { size: letter; margin: 1.8cm; }
body { font-family: sans-serif; font-size: 10.5pt; line-height: 1.45; color: #1f2937; }
h1, h2, h3 { color: #0f172a; margin-top: 1.2em; }
table { width: 100%; border-collapse: collapse; margin: 1em 0; font-size: 9pt; }
th, td { border: 1px solid #cbd5e1; padding: 6px 8px; text-align: left; vertical-align: top; }
th { background: #0f172a; color: #ffffff; }
tr:nth-child(even) { background: #f8fafc; }
code, pre { background: #f1f5f9; padding: 2px 4px; border-radius: 3px; font-size: 9pt; }
"""

try:
    import markdown as md_lib
except ImportError:
    md_lib = None

EXCEL_EXTENSIONS = {".xlsx", ".xlsm", ".xltx", ".xltm"}

logger = logging.getLogger("ask_gemini")

def write_pdf_output(markdown_text: str, pdf_path: Path, title: str = "Gemini Report") -> None:
    """Render Markdown response as a formatted PDF file, creating parent dirs if needed."""
    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    body_html = markdown.markdown(
        markdown_text,
        extensions=["tables", "fenced_code", "nl2br"],
    )
    full_html = (
        f"<!doctype html><html lang='es'><head><meta charset='utf-8'>"
        f"<title>{title}</title></head><body>{body_html}</body></html>"
    )
    HTML(string=full_html).write_pdf(
        str(pdf_path),
        stylesheets=[CSS(string=PDF_STYLESHEET)],
    )

def convert_excel_to_csvs(path: Path, tmp_dir: Path) -> list[Path]:
    """Convert each worksheet of an Excel workbook into temporary CSV files."""
    wb = openpyxl.load_workbook(path, data_only=True)
    generated: list[Path] = []
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            safe_sheet = "".join(c if c.isalnum() or c in ("-", "_") else "_" for c in sheet_name)
            out_path = tmp_dir / f"{path.stem}__{safe_sheet}.csv"
            with out_path.open("w", newline="", encoding="utf-8") as fh:
                writer = csv.writer(fh)
                for row in ws.iter_rows(values_only=True):
                    if any(cell is not None for cell in row):
                        writer.writerow(["" if cell is None else cell for cell in row])
            generated.append(out_path)
    finally:
        wb.close()
    return generated


def prepare_upload_paths(paths: list[Path], tmp_dir: Path) -> list[Path]:
    """Expand Excel workbooks into CSVs while keeping other attachments intact."""
    prepared: list[Path] = []
    for path in paths:
        if path.suffix.lower() in EXCEL_EXTENSIONS:
            logger.debug("Converting Excel workbook to CSV: %s", path)
            csv_paths = convert_excel_to_csvs(path, tmp_dir)
            logger.info("Converted %s into %d CSV sheet(s)", path.name, len(csv_paths))
            prepared.extend(csv_paths)
        elif path.suffix.lower() == ".xls":
            logger.info("Legacy .xls detected (%s); convert to .xlsx or .csv beforehand", path.name)
            prepared.append(path)
        else:
            prepared.append(path)
    return prepared

def resolve_date_path(raw_path: str | Path | None) -> Path | None:
    """Expand ~ and format date tokens ({date} or strftime directives) at runtime."""
    if raw_path is None:
        return None

    value = str(raw_path).strip()
    if not value:
        return None

    now = datetime.now()
    formatted = value.replace("{date}", now.strftime("%Y-%m-%d"))
    formatted = now.strftime(formatted)
    return Path(formatted).expanduser()


def write_text_output(text: str, output_path: Path) -> None:
    """Write model response to a UTF-8 .txt file, creating parent dirs if needed."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(text, encoding="utf-8")

def normalize_log_level(raw_level: str | None) -> int:
    """Allow only INFO (default) and DEBUG levels."""
    level = (raw_level or "INFO").strip().upper()
    if level == "DEBUG":
        return logging.DEBUG
    if level != "INFO":
        print(
            f"Warning: unsupported log level '{raw_level}'; defaulting to INFO.",
            file=sys.stderr,
        )
    return logging.INFO


def setup_logging(level: int, log_file: Path | None) -> None:
    """Configure stderr logging and optional file logging."""
    logger.setLevel(level)
    logger.handlers.clear()
    logger.propagate = False

    formatter = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    stderr_handler = logging.StreamHandler(sys.stderr)
    stderr_handler.setLevel(level)
    stderr_handler.setFormatter(formatter)
    logger.addHandler(stderr_handler)

    if log_file is not None:
        log_file.parent.mkdir(parents=True, exist_ok=True)
        file_handler = logging.FileHandler(log_file, encoding="utf-8")
        file_handler.setLevel(level)
        file_handler.setFormatter(formatter)
        logger.addHandler(file_handler)


def load_config(config_path: Path) -> dict:
    """Load and validate the JSON configuration file."""
    if not config_path.exists():
        print(f"Error: configuration file not found: {config_path}", file=sys.stderr)
        sys.exit(1)

    with config_path.open("r", encoding="utf-8") as handle:
        data = json.load(handle)

    if not isinstance(data, dict):
        print("Error: configuration file must contain a JSON object.", file=sys.stderr)
        sys.exit(1)

    return data


def resolve_files(cfg: dict, cli_files: list[Path]) -> list[Path]:
    """Combine config files and CLI files while preserving order."""
    raw_files = []
    cfg_files = cfg.get("files") or []
    if isinstance(cfg_files, list):
        raw_files.extend(Path(str(p)).expanduser() for p in cfg_files if str(p).strip())

    raw_files.extend(p.expanduser() for p in cli_files)

    resolved: list[Path] = []
    for path in raw_files:
        if not path.exists() or not path.is_file():
            logger.debug("Attachment lookup failed for path=%s", path)
            print(f"Error: attached file not found: {path}", file=sys.stderr)
            sys.exit(1)
        resolved.append(path)
    return resolved


def upload_attachments(client: genai.Client, paths: list[Path]) -> list:
    """Upload files via the Files API and return handles for generate_content."""
    uploaded = []
    for path in paths:
        mime_type, _ = mimetypes.guess_type(path.name)
        config = {"mime_type": mime_type} if mime_type else None
        logger.debug("Uploading attachment path=%s mime_type=%s", path, mime_type)
        handle = client.files.upload(file=str(path), config=config)
        logger.info("Uploaded attachment %s -> %s", path.name, handle.name)
        uploaded.append(handle)
    return uploaded


def build_email_html(body_text: str, title: str) -> str:
    """Render Markdown/text into an inline-styled HTML email body."""
    if md_lib is not None:
        body_html = md_lib.markdown(
            body_text,
            extensions=["tables", "fenced_code"],
        )
    else:
        logger.debug("Optional 'markdown' package not installed; using escaped text fallback.")
        body_html = f"<pre style='white-space:pre-wrap;'>{html.escape(body_text)}</pre>"

    safe_title = html.escape(title)
    return f"""\
<!doctype html>
<html>
  <body style="font-family: Arial, sans-serif; color: #222; line-height: 1.55; max-width: 720px; margin: 0 auto; padding: 16px;">
    <h2 style="margin-top: 0; color: #1a73e8; border-bottom: 1px solid #ddd; padding-bottom: 8px;">
      {safe_title}
    </h2>
    <div>
      {body_html}
    </div>
  </body>
</html>
"""

def send_result_email(
    smtp_host: str,
    smtp_port: int,
    sender: str,
    password: str,
    recipient: str,
    subject: str,
    body_text: str,
    attachments: list[Path] | None = None,
) -> None:
    """Send plain-text email with optional file attachments (e.g. generated PDF)."""
    msg = EmailMessage()
    msg["From"] = sender
    msg["To"] = recipient
    msg["Subject"] = subject
    msg.set_content(body_text)

    for path in attachments or []:
        if not path.is_file():
            logger.warning("Skipping missing email attachment: %s", path)
            continue
        mime_type, _ = mimetypes.guess_type(str(path))
        if mime_type:
            maintype, subtype = mime_type.split("/", 1)
        else:
            maintype, subtype = "application", "octet-stream"

        msg.add_attachment(
            path.read_bytes(),
            maintype=maintype,
            subtype=subtype,
            filename=path.name,
        )
        logger.debug("Attached %s (%s/%s) to email", path.name, maintype, subtype)

    logger.debug("Preparing SMTP email to %s via %s:%d", recipient, smtp_host, smtp_port)
    with smtplib.SMTP(smtp_host, smtp_port) as server:
        server.starttls()
        server.login(sender, password)
        server.send_message(msg)
    logger.info("Email sent to %s", recipient)

def get_email_settings(cfg: dict, args: argparse.Namespace) -> dict:
    """Resolve email settings from CLI overrides, config.json, and env fallback."""
    email_cfg = cfg.get("email") if isinstance(cfg.get("email"), dict) else {}

    email_from = (
        os.environ.get("ALERT_EMAIL_FROM")
        or str(email_cfg.get("email_from") or cfg.get("email_from") or "").strip()
    )
    email_pass = (
        os.environ.get("ALERT_EMAIL_PASS")
        or str(email_cfg.get("email_pass") or cfg.get("email_pass") or "").strip()
    )
    email_to = (
        os.environ.get("ALERT_EMAIL_TO")
        or str(email_cfg.get("email_to") or cfg.get("email_to") or "").strip()
    )
    smtp_host = str(email_cfg.get("smtp_host") or "smtp.gmail.com").strip()
    smtp_port = int(email_cfg.get("smtp_port") or 587)
    subject = (
        args.subject
        or str(email_cfg.get("subject") or "Gemini CLI Report").strip()
    )
    enabled = bool(args.email or email_cfg.get("enabled", False))

    return {
        "enabled": enabled,
        "smtp_host": smtp_host,
        "smtp_port": smtp_port,
        "email_from": email_from,
        "email_pass": email_pass,
        "email_to": email_to,
        "subject": subject,
    }


def main() -> None:
    default_config = Path(__file__).resolve().parent / "config.json"

    parser = argparse.ArgumentParser(
        description="Send a prompt and optional file attachments to Gemini."
    )
    parser.add_argument(
        "-c",
        "--config",
        type=Path,
        default=default_config,
        help="Path to the JSON config file",
    )
    parser.add_argument(
        "-f",
        "--file",
        dest="files",
        action="append",
        type=Path,
        default=[],
        help="File to attach (can be repeated for multiple files)",
    )
    parser.add_argument(
        "--keep-remote",
        action="store_true",
        help="Do not delete uploaded files from the Files API after generating",
    )
    parser.add_argument(
        "--email",
        action="store_true",
        help="Send the response via email regardless of config enabled flag",
    )
    parser.add_argument(
        "--subject",
        type=str,
        default="",
        help="Optional email subject override",
    )
    parser.add_argument(
        "--log-level",
        choices=["INFO", "DEBUG"],
        default="",
        help="Logging level override (INFO or DEBUG; default INFO)",
    )
    parser.add_argument(
        "--log-file",
        type=Path,
        default=None,
        help="Optional log file path override",
    )
    parser.add_argument(
        "prompt",
        nargs="*",
        help="Optional prompt override passed via CLI arguments",
    )
    parser.add_argument(
        "-o",
        "--output-file",
        type=Path,
        default=None,
        help="Path to save the response as a .txt file (supports {date} and strftime)",
    )
    parser.add_argument(
        "--output-pdf",
        type=Path,
        default=None,
        help="Path to save the response as a formatted PDF (supports {date} and strftime)",
    )

    args = parser.parse_args()

    cfg = load_config(args.config)

    raw_log_level = args.log_level or str(cfg.get("log_level") or "INFO")
    log_level = normalize_log_level(raw_log_level)

    raw_log_file = args.log_file or (
        Path(str(cfg["log_file"])).expanduser()
        if str(cfg.get("log_file") or "").strip()
        else None
    )
    setup_logging(log_level, raw_log_file)
    logger.debug("Loaded config from %s (level=%s)", args.config, logging.getLevelName(log_level))

    api_key = (
        os.environ.get("GEMINI_API_KEY")
        or str(cfg.get("gemini_api_key") or cfg.get("api_key") or "").strip()
    )
    model = str(cfg.get("model") or "gemini-3.5-flash-lite").strip()
    cli_prompt = " ".join(args.prompt).strip()
    prompt = cli_prompt or str(cfg.get("prompt") or "").strip()

    if not api_key:
        print(
            "Error: missing gemini_api_key in config.json (or GEMINI_API_KEY in environment).",
            file=sys.stderr,
        )
        sys.exit(1)
    if not model:
        print("Error: missing model in config.json.", file=sys.stderr)
        sys.exit(1)
    if not prompt:
        print(
            "Error: missing prompt in config.json or CLI arguments.",
            file=sys.stderr,
        )
        sys.exit(1)

    email_cfg = get_email_settings(cfg, args)
    file_paths = resolve_files(cfg, args.files)

    logger.debug("Prompt length=%d chars, attachments=%d", len(prompt), len(file_paths))
    client = genai.Client(api_key=api_key)
    uploaded_files = []

    with tempfile.TemporaryDirectory(prefix="gemini_xlsx_") as tmp_name:
        tmp_dir = Path(tmp_name)
        upload_paths = prepare_upload_paths(file_paths, tmp_dir)
        uploaded_files = upload_attachments(client, upload_paths)

        try:
            contents = [*uploaded_files, prompt] if uploaded_files else prompt
            logger.info("Requesting content from model=%s", model)
            response = client.models.generate_content(
                model=model,
                contents=contents,
            )
            output_text = response.text or ""
            print(output_text)

            cli_output = resolve_date_path(args.output_file)
            cfg_output = resolve_date_path(cfg.get("output_file") or cfg.get("output_txt"))
            output_path = cli_output or cfg_output
            if output_path is not None:
                logger.debug("Writing response to %s", output_path)
                write_text_output(output_text, output_path)
                logger.info("Saved response to %s", output_path)

            cli_pdf = resolve_date_path(args.output_pdf)
            cfg_pdf = resolve_date_path(cfg.get("output_pdf"))
            pdf_path = cli_pdf or cfg_pdf
            if pdf_path is not None:
               logger.debug("Rendering PDF response to %s", pdf_path)
               write_pdf_output(
                   output_text,
                   pdf_path,
                   title=email_cfg.get("subject") or "Gemini Report",
               )
               logger.info("Saved PDF response to %s", pdf_path)

            if email_cfg["enabled"]:
                email_attachments = [pdf_path] if pdf_path is not None else []
                send_result_email(
                smtp_host=email_cfg["smtp_host"],
                smtp_port=email_cfg["smtp_port"],
                sender=email_cfg["email_from"],
                password=email_cfg["email_pass"],
                recipient=email_cfg["email_to"],
                subject=email_cfg["subject"],
                body_text=output_text,
                attachments=email_attachments,
            )
        finally:
            if not args.keep_remote:
                for handle in uploaded_files:
                    try:
                        logger.debug("Deleting remote file handle=%s", handle.name)
                        client.files.delete(name=handle.name)
                    except Exception as exc:
                        logger.debug("Failed to delete remote file %s: %s", handle.name, exc)

if __name__ == "__main__":
    main()
