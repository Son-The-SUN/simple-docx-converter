# docx-converter

A simple Windows GUI app that converts legacy Word **.doc** files to **.docx**
in a selected folder and all its subfolders.  Works with SharePoint folders
that are synced to the local machine (via OneDrive / SharePoint sync client).

---

## Requirements

| Requirement    | Notes                                           |
| -------------- | ----------------------------------------------- |
| Windows        | COM automation is Windows-only                  |
| Microsoft Word | Any version that supports`.docx` (Word 2007+) |
| Python 3.8+    | Tested on 3.10 / 3.11                           |
| pywin32        | See install step below                          |

---

## Setup

```bash
pip install -r requirements.txt
```

> **First-time pywin32 setup** — after `pip install pywin32` run the
> post-install script once so COM registration is complete:
>
> ```
> python -m pywin32_postinstall -install
> ```

---

## Usage

```bash
python converter.py
```

1. Click **Browse…** and pick the root folder (local path or SharePoint-synced path).
2. Choose options:
   - **Skip** if a `.docx` already exists with the same name.
   - **Delete** the original `.doc` after a successful conversion.
3. Click **▶ Start Conversion**.

Progress and per-file results are shown in the log pane.  **Stop** halts the
run after the file currently being converted finishes.

---

## Notes

- Temp/lock files (`~$*.doc`) are automatically skipped.
- If a SharePoint file is *online-only* (cloud icon), Windows will download it
  automatically when Word opens it — no extra steps needed.
- The app launches a single hidden Word instance and reuses it for all files,
  which is fast and avoids repeated startup overhead.
