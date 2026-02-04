# PST to cPanel Email Migration Tool (Outlook PST to IMAP)

Move Outlook PST backups into cPanel email accounts fast and safely. This Python tool imports `.pst` files to any cPanel mailbox over IMAP, preserving folder structure and message dates. Ideal for hosting migrations, email backups, and Outlook-to-cPanel transfers.

## Why This Tool

If you need a **PST to cPanel migration** tool, this script handles the heavy lifting:
- Import Outlook PST backups into cPanel email via IMAP
- Preserve folder structure (Outlook → IMAP/cPanel conventions)
- Keep message dates from headers
- Support batch migrations with a CSV
- Dry-run and verbose modes for safe testing

Common searches this repo targets:
- "migrate Outlook PST to cPanel email"
- "PST to cPanel IMAP import tool"
- "import PST into cPanel mailbox"
- "Outlook backup to cPanel email migration"

## Features

- Single mailbox import or batch migrations from CSV
- Dry-run mode to preview actions
- Progress bars for large PST files
- Automatic folder mapping (Outlook → cPanel IMAP)
- Temporary extraction cleanup

## Requirements

- Python 3.8+
- `readpst` from `libpst`

Install dependencies:

```bash
pip install -r requirements.txt
```

Install `libpst` (macOS example):

```bash
brew install libpst
```

On Linux, install via your package manager (for example: `apt install libpst` or `yum install libpst`).

## Usage

### 1) Batch migration with CSV

Create a CSV file from `clients.csv.example`:

```bash
cp clients.csv.example clients.csv
```

Run:

```bash
python pst_to_cpanel.py --config clients.csv
```

### 2) Single mailbox migration

```bash
python pst_to_cpanel.py \
  --pst /path/to/mailbox.pst \
  --server mail.example.com \
  --email user@example.com \
  --password "your_password"
```

### 3) Dry run (no changes)

```bash
python pst_to_cpanel.py --config clients.csv --dry-run
```

### 4) Verbose logging

```bash
python pst_to_cpanel.py --config clients.csv --verbose
```

## CSV Format

See `clients.csv.example` for the expected headers. This supports batch imports of multiple Outlook PST backups into different cPanel mailboxes.

## How It Works

1. Extracts PST contents to a temporary directory with `readpst`
2. Maps Outlook folders to IMAP/cPanel-friendly names
3. Uploads messages to the target mailbox over IMAP
4. Preserves dates using email headers
5. Cleans up temporary files

## Notes and Tips

- Always test with `--dry-run` before production migrations.
- Large PST files can take time; leave verbose logging on for visibility.
- Make sure the cPanel mailbox has enough quota for the import.

## Troubleshooting

- **`readpst` not found**: Install `libpst` and ensure `readpst` is in your PATH.
- **Authentication failed**: Verify IMAP is enabled in cPanel and credentials are correct.
- **Folder mismatch**: The tool maps common Outlook folders automatically; custom folder names are imported as-is.

## License

MIT License
