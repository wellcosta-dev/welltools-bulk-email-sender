# wellcosta-dev / email-sender

> Kostyál Árpád — [wellcosta.dev](https://wellcosta.dev)

Bulk email sender with a modern GUI. Load contacts from CSV or Excel, write a template with placeholders, and send via any SMTP server.

## Features

- **CSV & Excel support** — load contacts from `.csv` or `.xlsx`
- **Template placeholders** — use `{name}`, `{email}`, or any column name
- **HTML & plain text** — auto-detected from body content
- **SMTP presets** — Gmail, Outlook, Yahoo, Zoho, or custom
- **Connection test** — verify SMTP before sending
- **Send delay** — configurable delay between emails
- **Live log** — real-time status per email
- **Stop button** — cancel sending at any time
- **Persistent state** — SMTP settings and template saved between sessions
- **Dark UI** — consistent with the wellcosta-dev tool suite

## CSV format

```csv
email,name,company
pelda@email.hu,Kovács János,ACME Kft.
masik@email.hu,Nagy Péter,XYZ Zrt.
```

## Template placeholders

```
Tárgy: Ajánlatunk, {name}!
Szöveg: Tisztelt {name}! A(z) {company} számára az alábbi ajánlatot...
```

## Installation

```bash
pip install -r requirements.txt
python email_sender.py
```

## Requirements

- Python 3.9+
- PyQt6
- openpyxl (Excel támogatáshoz)

## Config

Settings saved to `~/.wellcosta/email_sender.json`

## License

MIT