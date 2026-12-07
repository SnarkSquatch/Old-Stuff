# Legacy Windows Automation Archive

Archived early VBScript utilities written while learning Windows scripting, `FileSystemObject`, and COM interfaces prior to moving into Python, PowerShell, and C/C++.

> **Archive Note:** These scripts represent early experiments and rough drafts kept for historical reference rather than production or hardened tooling.

## Included Scripts

### `scan` (Recursive File & Creation-Date Lister)
- Prompts for a drive letter, walks directories recursively via `Scripting.FileSystemObject`, and writes file paths and creation timestamps to a text file on the user's Desktop (`Results.txt`, incrementing to `Results1.txt`, etc. if a file already exists).
- **Notes / Limitations:** Requires the target output folder (`Desktop\Scan`) to exist beforehand, only wraps `GetFolder` in `On Error Resume Next`, and can be slow or hit permission errors on large/restricted trees.

### `update` (Windows Update Agent COM Draft)
- Uses `Microsoft.Update.Session` to search for applicable updates, prompt for EULAs via standard input, and download/install selected updates.
- **Notes / Limitations:** Intended for `cscript.exe` console execution (`WScript.StdIn.Readline`) and contains early syntax/query bugs that need cleanup before use.

## Usage
- **Environment:** Windows scripting host (`cscript.exe` / `wscript.exe`).
- **Status:** Archived reference material only.
