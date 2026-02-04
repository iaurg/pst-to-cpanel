#!/usr/bin/env python3
"""
PST to cPanel IMAP Migration Tool

Migrates Outlook .pst backup files to cPanel email accounts via IMAP.
Supports batch processing of multiple clients via CSV configuration.
"""

import argparse
import csv
import email
import logging
import os
import shutil
import subprocess
import sys
import tempfile
from email.utils import parsedate_to_datetime
from pathlib import Path

from dateutil import parser as date_parser
from imapclient import IMAPClient
from tqdm import tqdm

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

# Folder mapping from Outlook to cPanel IMAP
FOLDER_MAPPING = {
    'Inbox': 'INBOX',
    'Sent Items': 'INBOX.Sent',
    'Sent': 'INBOX.Sent',
    'Deleted Items': 'INBOX.Trash',
    'Trash': 'INBOX.Trash',
    'Drafts': 'INBOX.Drafts',
    'Junk E-mail': 'INBOX.spam',
    'Junk': 'INBOX.spam',
    'Spam': 'INBOX.spam',
    'Outbox': 'INBOX.Drafts',
}


def check_readpst_installed():
    """Check if readpst is installed (from libpst)."""
    if shutil.which('readpst') is None:
        logger.error("readpst not found. Install libpst via: brew install libpst")
        sys.exit(1)


def extract_pst(pst_path: str, output_dir: str, verbose: bool = False) -> bool:
    """
    Extract PST file using readpst.

    Args:
        pst_path: Path to the PST file
        output_dir: Directory to extract emails to
        verbose: Enable verbose output

    Returns:
        True if extraction succeeded, False otherwise
    """
    cmd = [
        'readpst',
        '-e',  # Extract each email as separate file
        '-D',  # Include deleted items
        '-o', output_dir,
        pst_path
    ]

    if verbose:
        logger.info(f"Running: {' '.join(cmd)}")

    try:
        result = subprocess.run(
            cmd,
            capture_output=True,
            text=True
        )
        if result.returncode != 0:
            logger.error(f"readpst failed: {result.stderr}")
            return False
        return True
    except Exception as e:
        logger.error(f"Failed to run readpst: {e}")
        return False


def map_folder_name(outlook_folder: str) -> str:
    """
    Map Outlook folder name to cPanel IMAP folder name.
    
    Args:
        outlook_folder: Original Outlook folder name (e.g. "file.pst/Top of Store/Inbox")
        
    Returns:
        cPanel IMAP folder path
    """
    parts = outlook_folder.replace('\\', '/').split('/')
    
    # 1. Clean up path parts
    # Remove top-level if it looks like a filename (contains @ or ends in .pst/.001)
    if parts and ('@' in parts[0] or parts[0].endswith(('.pst', '.001'))):
        parts.pop(0)
        
    # Remove common Outlook roots
    IGNORED_ROOTS = {
        'Top of Information Store', 
        'Início do Repositório de Informações',
        'Início-do-Repositório-de-Informações',
        'Personal Folders',
        'Dossiers personnels',
        'Arquivos de Dados do Outlook'
    }
    
    if parts and parts[0] in IGNORED_ROOTS:
        parts.pop(0)

    # Reassemble clean path
    if not parts:
        return 'INBOX'
        
    clean_path = '/'.join(parts)
    
    # 2. Check direct mapping (case-insensitive)
    # Common mappings including Portuguese and hyphenated versions from readpst
    MAPPING = {
        'inbox': 'INBOX',
        'caixa de entrada': 'INBOX',
        'caixa-de-entrada': 'INBOX',
        'sent items': 'INBOX.Sent',
        'sent': 'INBOX.Sent',
        'itens enviados': 'INBOX.Sent',
        'itens-enviados': 'INBOX.Sent',
        'deleted items': 'INBOX.Trash',
        'trash': 'INBOX.Trash',
        'itens excluídos': 'INBOX.Trash',
        'itens-excluídos': 'INBOX.Trash',
        'lixeira': 'INBOX.Trash',
        'drafts': 'INBOX.Drafts',
        'rascunhos': 'INBOX.Drafts',
        'junk e-mail': 'INBOX.spam',
        'junk': 'INBOX.spam',
        'spam': 'INBOX.spam',
        'lixo eletrônico': 'INBOX.spam',
        'outbox': 'INBOX.Drafts',
        'caixa de saída': 'INBOX.Drafts'
    }
    
    clean_lower = clean_path.lower()
    if clean_lower in MAPPING:
        return MAPPING[clean_lower]
        
    # 3. For other folders, standardize separator
    # cPanel uses dot separator usually, but IMAPClient handles creation.
    # We prefix with INBOX for organization unless it is INBOX itself
    clean_name = clean_path.replace('/', '.').replace('\\', '.')
    return f"INBOX.{clean_name}"


def get_email_date(msg):
    """
    Extract date from email message.

    Args:
        msg: Email message object

    Returns:
        datetime object or None
    """
    date_str = msg.get('Date')
    if not date_str:
        return None

    try:
        return parsedate_to_datetime(date_str)
    except Exception:
        try:
            return date_parser.parse(date_str)
        except Exception:
            return None


def parse_status_file(status_path: Path) -> dict:
    """
    Parse readpst status file to get read/unread flags.

    Args:
        status_path: Path to the status file

    Returns:
        Dictionary mapping email filenames to their flags
    """
    flags = {}
    if not status_path.exists():
        return flags

    try:
        with open(status_path, 'r') as f:
            for line in f:
                # Status file format varies, try to parse common formats
                parts = line.strip().split('\t')
                if len(parts) >= 2:
                    filename = parts[0]
                    status = parts[1].lower()
                    flags[filename] = 'read' in status
    except Exception:
        pass

    return flags


def collect_emails(extract_dir: Path) -> list:
    """
    Collect all extracted email files with their folder paths.

    Args:
        extract_dir: Directory containing extracted emails

    Returns:
        List of tuples (email_path, folder_name)
    """
    emails = []

    for root, dirs, files in os.walk(extract_dir):
        for filename in files:
            if filename.endswith(('.eml', '.msg')) or not filename.startswith('.'):
                filepath = Path(root) / filename

                # Skip non-email files
                if filepath.suffix in ('.txt', '.log', '.status'):
                    continue

                # Get relative folder path from extract dir
                rel_path = Path(root).relative_to(extract_dir)
                folder_name = str(rel_path) if str(rel_path) != '.' else 'Inbox'

                # Try to read as email to verify it's valid
                try:
                    with open(filepath, 'rb') as f:
                        content = f.read()
                        # Quick check for email-like content
                        if b'From:' in content or b'Subject:' in content or b'Date:' in content:
                            emails.append((filepath, folder_name))
                except Exception:
                    continue

    return emails


def migrate_client(
    client_name: str,
    pst_path: str,
    imap_server: str,
    email_addr: str,
    password: str,
    imap_port: int = 993,
    use_ssl: bool = True,
    dry_run: bool = False,
    verbose: bool = False
) -> dict:
    """
    Migrate a single client's PST file to their IMAP account.

    Args:
        client_name: Name of the client (for logging)
        pst_path: Path to the PST file
        imap_server: IMAP server hostname
        email_addr: Email address / username
        password: IMAP password
        imap_port: IMAP port (default 993)
        use_ssl: Use SSL connection (default True)
        dry_run: Don't actually upload, just show what would be done
        verbose: Enable verbose logging

    Returns:
        Dictionary with migration statistics
    """
    stats = {
        'client': client_name,
        'total_emails': 0,
        'uploaded': 0,
        'failed': 0,
        'folders_created': 0
    }

    logger.info(f"Starting migration for: {client_name}")

    # Check PST file exists
    if not os.path.exists(pst_path):
        logger.error(f"PST file not found: {pst_path}")
        return stats

    # Create temporary directory for extraction
    with tempfile.TemporaryDirectory() as temp_dir:
        logger.info("Extracting PST to temporary directory...")

        # Extract PST
        if not extract_pst(pst_path, temp_dir, verbose):
            logger.error("PST extraction failed")
            return stats

        # Collect all emails
        extract_path = Path(temp_dir)
        emails = collect_emails(extract_path)
        stats['total_emails'] = len(emails)

        logger.info(f"Found {len(emails)} emails to migrate")

        if dry_run:
            # Just show what would be done
            folders = set()
            for _, folder in emails:
                imap_folder = map_folder_name(folder)
                folders.add(imap_folder)

            logger.info("Dry run - would create folders:")
            for folder in sorted(folders):
                logger.info(f"  {folder}")
            logger.info(f"Would upload {len(emails)} emails")
            stats['uploaded'] = len(emails)
            return stats

        # Connect to IMAP server
        try:
            logger.info(f"Connecting to {imap_server}:{imap_port}...")
            imap = IMAPClient(imap_server, port=imap_port, ssl=use_ssl)
            imap.login(email_addr, password)
            logger.info("IMAP connection established")
        except Exception as e:
            logger.error(f"IMAP connection failed: {e}")
            return stats

        try:
            # Get existing folders
            existing_folders = set()
            for flags, delimiter, name in imap.list_folders():
                existing_folders.add(name)

            # Track folders we've created this session
            created_folders = set()

            # Process emails with progress bar
            for email_path, outlook_folder in tqdm(emails, desc=f"Uploading {client_name}"):
                try:
                    # Map to IMAP folder
                    imap_folder = map_folder_name(outlook_folder)

                    # Create folder if needed
                    if imap_folder not in existing_folders and imap_folder not in created_folders:
                        try:
                            imap.create_folder(imap_folder)
                            created_folders.add(imap_folder)
                            stats['folders_created'] += 1
                            if verbose:
                                logger.info(f"Created folder: {imap_folder}")
                        except Exception as e:
                            # Folder might already exist
                            if verbose:
                                logger.warning(f"Could not create folder {imap_folder}: {e}")

                    # Read email
                    with open(email_path, 'rb') as f:
                        email_content = f.read()

                    # Parse to get date
                    msg = email.message_from_bytes(email_content)
                    msg_date = get_email_date(msg)

                    # Determine flags (default to unread)
                    # readpst doesn't reliably preserve read status, so we leave as unread
                    flags = []

                    # Upload to IMAP
                    imap.append(imap_folder, email_content, flags, msg_date)
                    stats['uploaded'] += 1

                except Exception as e:
                    stats['failed'] += 1
                    if verbose:
                        logger.warning(f"Failed to upload {email_path}: {e}")

        finally:
            imap.logout()

    logger.info(f"Migration complete for {client_name}: {stats['uploaded']}/{stats['total_emails']} emails uploaded")
    return stats


def load_csv_config(csv_path: str) -> list:
    """
    Load client configurations from CSV file.

    Args:
        csv_path: Path to CSV config file

    Returns:
        List of client configuration dictionaries
    """
    clients = []

    with open(csv_path, 'r', newline='') as f:
        reader = csv.DictReader(f)
        for row in reader:
            # Parse boolean for use_ssl
            use_ssl = row.get('use_ssl', 'true').lower() in ('true', '1', 'yes')

            clients.append({
                'client_name': row['client_name'],
                'pst_path': row['pst_path'],
                'imap_server': row['imap_server'],
                'email': row['email'],
                'password': row['password'],
                'imap_port': int(row.get('imap_port', 993)),
                'use_ssl': use_ssl
            })

    return clients


def main():
    parser = argparse.ArgumentParser(
        description='Migrate PST files to cPanel IMAP accounts'
    )

    # Config file mode
    parser.add_argument(
        '--config', '-c',
        help='Path to CSV config file with client details'
    )

    # Single client mode
    parser.add_argument('--pst', help='Path to PST file')
    parser.add_argument('--server', help='IMAP server hostname')
    parser.add_argument('--email', help='Email address')
    parser.add_argument('--password', help='IMAP password')
    parser.add_argument('--port', type=int, default=993, help='IMAP port (default: 993)')
    parser.add_argument('--no-ssl', action='store_true', help='Disable SSL')

    # Options
    parser.add_argument(
        '--dry-run', '-n',
        action='store_true',
        help='Show what would be done without uploading'
    )
    parser.add_argument(
        '--verbose', '-v',
        action='store_true',
        help='Enable verbose logging'
    )

    args = parser.parse_args()

    if args.verbose:
        logging.getLogger().setLevel(logging.DEBUG)

    # Check readpst is available
    check_readpst_installed()

    clients = []

    if args.config:
        # Load from CSV
        if not os.path.exists(args.config):
            logger.error(f"Config file not found: {args.config}")
            sys.exit(1)
        clients = load_csv_config(args.config)
        logger.info(f"Loaded {len(clients)} clients from {args.config}")

    elif args.pst and args.server and args.email and args.password:
        # Single client mode
        clients = [{
            'client_name': Path(args.pst).stem,
            'pst_path': args.pst,
            'imap_server': args.server,
            'email': args.email,
            'password': args.password,
            'imap_port': args.port,
            'use_ssl': not args.no_ssl
        }]
    else:
        parser.print_help()
        print("\nError: Provide either --config or all of --pst, --server, --email, --password")
        sys.exit(1)

    # Process all clients
    all_stats = []
    for client in clients:
        stats = migrate_client(
            client_name=client['client_name'],
            pst_path=client['pst_path'],
            imap_server=client['imap_server'],
            email_addr=client['email'],
            password=client['password'],
            imap_port=client['imap_port'],
            use_ssl=client['use_ssl'],
            dry_run=args.dry_run,
            verbose=args.verbose
        )
        all_stats.append(stats)

    # Print summary
    print("\n" + "=" * 60)
    print("Migration Summary")
    print("=" * 60)

    total_emails = 0
    total_uploaded = 0
    total_failed = 0

    for stats in all_stats:
        print(f"\n{stats['client']}:")
        print(f"  Total emails: {stats['total_emails']}")
        print(f"  Uploaded: {stats['uploaded']}")
        print(f"  Failed: {stats['failed']}")
        print(f"  Folders created: {stats['folders_created']}")

        total_emails += stats['total_emails']
        total_uploaded += stats['uploaded']
        total_failed += stats['failed']

    print("\n" + "-" * 60)
    print(f"Total: {total_uploaded}/{total_emails} emails uploaded, {total_failed} failed")


if __name__ == '__main__':
    main()
