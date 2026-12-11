# Jira Service Management Secrets Scanner

A command-line tool that scans Jira Service Management (ServiceDesk) requests for exposed secrets such as API keys, access tokens and credentials. It checks request summaries, descriptions, custom text fields, comments (including internal comments visible to agents) and, optionally, attachments. Findings are written to an Excel report and can be emailed through AWS SES.

## Features

- Scans every service desk visible to the API token, or a selected subset.
- Two discovery modes:
  - `jql` (default): searches all issues of each service desk project through the Jira search API. It returns the full set of issues the account can browse.
  - `jsm`: lists requests through the Jira Service Management API, matching the customer portal view. It can return fewer requests than `jql`.
- Filters by request status: open, closed or both.
- Detects secrets with a regex pattern file, the built-in fallback patterns, or TruffleHog v3 YAML detectors, with keyword filters.
- Scans attachments, including text and code files, PDF, DOCX, images (OCR), and ZIP archives (one level deep).
- Ignore list for known false positives.
- Output: XLSX report (always when findings exist), optional JSON export.
- Email: a summary with the report attached to a recipient list, and optional per-author notifications, through AWS SES.

## Requirements

- Python 3.9 or newer
- Python packages:
  ```bash
  pip install requests openpyxl
  # optional
  pip install pyyaml              # TruffleHog YAML detectors
  pip install pymupdf python-docx # PDF and DOCX attachments
  pip install pytesseract pillow  # OCR for images (also needs the tesseract binary)
  pip install pillow-heif         # HEIC images
  pip install boto3               # email through AWS SES
  ```
- For OCR, install the Tesseract binary, for example `apt install tesseract-ocr tesseract-ocr-rus`.

## Authentication

Create an Atlassian API token at https://id.atlassian.com/manage-profile/security/api-tokens.

Provide credentials with a `.env` file (recommended) or command-line flags:

```env
JIRA_EMAIL=you@company.com
JIRA_TOKEN=your_api_token
JIRA_URL=https://your-company.atlassian.net
```

Restrict the file's permissions:

```bash
chmod 600 .env
```

The account behind the token needs the **Browse projects** permission on the projects you scan. For requests visible only through the portal, it also needs agent or participant access in the service desk. Errors such as `Issue does not exist or you do not have permission to see it` (HTTP 404) mean the token cannot see that issue.

For AWS SES, use the standard AWS credential chain (environment variables or an AWS CLI profile). The sender address must be verified in SES.

## Usage

Scan everything the account can see:

```bash
python3 jsm_scanner.py --env --scan-secrets
```

Scan one service desk, open requests only, with attachments:

```bash
python3 jsm_scanner.py --env --scan-secrets --desks DOITIT --statuses open --scan-attachments
```

Export XLSX and JSON, using 5 workers:

```bash
python3 jsm_scanner.py --env --scan-secrets --workers 5 --json -o report
```

Email the summary and report to the security team:

```bash
python3 jsm_scanner.py --env --scan-secrets \
  --email-sender sec@company.com \
  --email-recipient soc@company.com
```

Notify authors of their own findings, limited to company domains:

```bash
python3 jsm_scanner.py --env --scan-secrets \
  --email-sender sec@company.com \
  --notify-authors --notify-domain company.com
```

## Options

| Option | Description |
|---|---|
| `-e, --email` | Atlassian account email (or `JIRA_EMAIL`) |
| `-t, --token` | API token (or `JIRA_TOKEN`). Prefer `.env` over the command line, since shell history keeps it. |
| `-u, --url` | Jira base URL (or `JIRA_URL`) |
| `--env` / `--env-file` | Load credentials from `.env` (default path `.env`) |
| `--scan-secrets` | Run the scan. Without it, the script only checks the connection. |
| `--desks` | Comma-separated service desk project keys or IDs. Default: all visible desks. |
| `--source {jql,jsm}` | Discovery mode. Default: `jql`. |
| `--statuses` | `open`, `closed`, or `open,closed` (default) |
| `--ownership` | `requestOwnership` value for `--source jsm` (default `ALL_REQUESTS`) |
| `--max-requests` | Limit requests per desk (0 = no limit) |
| `--workers` | Parallel threads (default 5) |
| `--scan-attachments` | Scan attachments |
| `--max-attachment-size` | Skip attachments larger than this, for example `2mb` or `500kb` |
| `--patterns` | Pattern file in `Name:::Regex:::GroupIndex` format (default `secret_patterns.txt`) |
| `-tp, --trufflehog` | TruffleHog v3 YAML detectors file |
| `-tk, --th-keywords` | Include only detectors with these keywords |
| `-tek, --th-exclude-keywords` | Exclude detectors with these keywords |
| `--ignore-file` | Ignore list, one entry per line: `ISSUE-KEY:SecretType:SecretValue` (`*` matches any issue) |
| `-nd, --no-duplicates` | Remove duplicate findings with the same issue and value |
| `-o, --output` | Base name for the report files (default `jsm_secrets_<timestamp>`) |
| `--json` | Also write a JSON file |
| `-q, --quiet` | Less console output |
| `--email-sender` | Sender address, verified in SES |
| `--email-recipient` | Comma-separated recipients for the summary |
| `--aws-region` | SES region (default `eu-central-1`) |
| `--notify-authors` | Email each author their own findings |
| `--notify-domain` | Only notify authors whose domain is in this comma-separated list |

## Output

- **XLSX report** (`<output>.xlsx`): a *Found Secrets* sheet with one row per finding (service desk, request key and URL, summary, reporter, created date, status, location, secret type, value and context), plus a *Statistics* sheet.
- **JSON report** (`<output>.json`, with `--json`): the same findings with scan statistics.

Findings show where the secret was found, for example `Description`, `Comment 3 (internal)`, `Field: customfield_10001`, or `Attachment: archive.zip/config/settings.py`.

## Security considerations

- **Reports contain the secrets in plain text.** Store them securely, limit who can access them, and delete them after remediation.
- **Rotate every exposed credential.** Scanning finds secrets but does not invalidate them.
- Do not commit `.env`, reports or tokens to version control. Add them to `.gitignore`:
  ```gitignore
  .env
  *.xlsx
  *.json
  .jira_scanner_*
  ```
- Email notifications send the secrets to the requests' authors. Use `--notify-domain` to limit recipients.
- Use a token from an account with the minimum access needed.

## Limitations

- Requests not visible to the token's account are skipped and reported as errors. The total count is only as complete as the account's permissions.
- `--source jsm` may return fewer requests than the Jira UI shows. Use the default `jql` source for full coverage.
- Attachments are read for supported formats only: text and code files, PDF, DOCX, images (OCR), and ZIP archives. Nested archives and other binary formats are skipped.
- OCR accuracy depends on image quality and the installed Tesseract language packs.
- Each issue requires one comment request, so large projects take time. Expect several thousand API calls for a project with about 10,000 issues. Rate limits (HTTP 429) are retried automatically.
- Internal comments are returned only if the account can see them.
