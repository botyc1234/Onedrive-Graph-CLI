# OneDrive Graph CLI

A lightweight CLI tool for browsing OneDrive via Microsoft Graph API.

## Features

- Supports multiple OneDrive accounts
- Device Code Flow login
- Browse OneDrive files
- Cache directory structure
- Get file metadata
- Generate temporary download URL
- Batch export links

## Compatibility

Supported:
- Microsoft OneDrive Personal
- Microsoft 365 / OneDrive for Business (Global cloud)

Not supported:
- Microsoft 365 operated by 21Vianet (China cloud / 世纪互联版)

## Installation

```bash
# Clone the repository
git clone https://github.com/botyc1234/Onedrive-Graph-CLI.git
cd Onedrive-Graph-CLI

# Install dependencies
pip install requests pyperclip hashlib
```

## Quick Start

### 1. Login

```bash
py onedrive_cli.py
```

First-time run will prompt for login:
- Enter the config name you want
- Enter your Azure App Client ID
- Select your account type
- Follow the device code flow to authenticate
- Configuration is saved to `'name'.json`

### 2. Basic Navigation

```bash
/ > ls
1. [Folder] Documents
2. [Folder] Photos
3. report.pdf

/ > cd 1
/Documents > ls
1. [Folder] Projects
2. invoice.docx

/Documents > back
/ > pwd
/
```

### 3. File Operations

```bash
# Get file information
/ > info report.pdf
Name: report.pdf
Size: 245760 bytes
Last Modified: 2026-07-31T10:30:00Z
ID: XXXXX
Web URL: XXXXX

# Generate download link
/ > url report.pdf
Temporary download link: https://...
Permanent share link: https://...
✔ Copied to clipboard
```

### 4. Batch Operations

```bash
# Export all files in current directory
/ > url --all
✔ Exported 42 links to output.json

# Export specific range with recursion depth
/ > info --scope 2 5 --depth 3
✔ Exported 15 items to output.json

# Find files
/ > find "project"
project_plan.docx
project_budget.xlsx
```

## Commands Reference

| Command | Description |
|---------|-------------|
| `ls` | List files in current directory |
| `cd <name\|index>` | Change directory |
| `back` | Go to parent directory |
| `pwd` | Show current path |
| `info <name\|index>` | Display file/directory details |
| `url <name\|index>` | Generate download links (copies to clipboard) |
| `find <keyword>` | Search files by name |
| `tree` | Show folder tree structure |
| `refresh` | Manually refresh cache |
| `login` | Re-authenticate with OneDrive |
| `logout` | Log out of the current account to choose/create another one |
| `local_folder` | Link a local folder with OneDrive |
| `exit` | Exit the CLI |

### Batch Arguments

| Argument | Description | Example |
|----------|-------------|---------|
| `--all` | Process all items in current directory | `url --all` |
| `--scope <start> <end>` | Process items by index range (inclusive) | `info --scope 2 5` |
| `--depth <N>` | Limit recursion depth when traversing folders | `url --all --depth 3` |
| `--format <format1>,<format2>` | Only output files in a certain format | `info --all --format .txt,.pdf,.doc` |
| `--sha256` | Show the sha256 hash | `info --sha256` |
| `--delete` | When you logout\exit cli, delete current account config file | `exit --delete` |

**Note:** When `--all`, `--scope`, or `--depth` is used, results are automatically exported to `output.json` instead of printing to console.

## Output Format

### `output.json` for `info` command
```json
[
  {
    "name": "report.pdf",
    "path": "Documents/report.pdf",
    "size": 245760,
    "lastModifiedDateTime": "2026-07-31T10:30:00Z",
    "id": "123abc...",
    "webUrl": "https://...",
    "downloadUrl": "https://...",
    "permanent": "drives/xyz/items/123abc...",
    "sha256": "52f7xxxxxxxx295f"
  }
]
```

### `output.json` for `url` command
```json
[
  {
    "name": "Documents/report.pdf",
    "temporary_url": "https://...",
    "share_url": "https://...?download=1"
  }
]
```

## Configuration

The tool creates `'name'.json` with the following structure:

```json
{
  "name": "name",
  "client_id": "your-client-id",
  "tenant": "common",
  "refresh_token": "encrypted-refresh-token"
}
```

### Setting Up an Azure App

1. Go to [Azure App Registrations](https://portal.azure.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade)
2. Create a new registration
3. Add permissions: `Files.Read` and `offline_access`
4. Copy the Client ID
5. Use it during login

## Dependencies

- `requests` - HTTP client for Graph API calls
- `pyperclip` - Clipboard integration (optional, gracefully falls back)

## Limitations

- Read-only operations (no upload, delete, or rename)
- Rate limits apply (Graph API quota)
- Large folder structures may require significant API calls

## Troubleshooting

If you encounter `SSL: UNEXPECTED_EOF_WHILE_READING` error, it's usually a network issue. Try:
- Disable VPN/proxy
- Upgrade: `pip install --upgrade urllib3 certifi`
- Or wait and retry later
