# Meesho RTO — Pendency Dashboard

Loads the latest `lm*rto*pendency*dump*` file (Google Drive or local), builds **RTO_MANI_LINK** and **RTO_IN** location-wise tables, pushes to Google Sheets (**RTO Dashboard**, **RTO Data**), and optionally sends the dashboard image to **WhatsApp**.

## Run locally

```bash
pip install -r requirements.txt
# service_account_key.json in this folder; share Sheet + Drive folder with the service account
python rto_pendency_dashboard.py --sheet
```

Optional: `--no-whatsapp`, `--drive-folder FOLDER_ID`, or set `RTO_PENDENCY_DRIVE_FOLDER_ID` in `.env`.

## GitHub Actions

Workflow: [`.github/workflows/rto-pendency-dashboard.yml`](.github/workflows/rto-pendency-dashboard.yml)

- **Schedule:** once daily at **12:30 PM IST** (`cron: 0 7 * * *` UTC).
- **Manual:** Actions → *RTO Pendency Dashboard* → *Run workflow*.

### Secrets

| Secret | Required | Description |
|--------|----------|-------------|
| `SERVICE_ACCOUNT_JSON` | Yes | Full JSON of the Google service account key |
| `WHAPI_TOKEN` | For WhatsApp | WHAPI token |
| `WHATSAPP_PHONE` | For WhatsApp | Recipient(s) |
| `RTO_PENDENCY_DRIVE_FOLDER_ID` | No | Shared Drive folder for source dumps (see `drive_source_utils` defaults) |
| `HTML_TO_IMAGE_SERVICE_URL` | No | Render html-to-image base URL — skips Chrome on the runner |

Repository: [github.com/arunrajt-hub/Meesho_RTO](https://github.com/arunrajt-hub/Meesho_RTO)
