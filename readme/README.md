# Daily Notes Merger & Anonymizer

## Overview

This Python GUI application:
1. Finds and collects Word documents (`.docx`) from a structured folder hierarchy containing daily notes.
2. Filters them by date range or accepts drag-and-drop of arbitrary files.
3. Merges their contents (paragraphs and tables) into a single Word document.
4. Anonymizes sensitive names by replacing them with `service user`.
5. Produces a single output file named after the included date range.

The tool supports downstream AI analysis while leaving the original files untouched.

## Folder & File Structure

Example root structure:

```
C:\Users\Linco\OneDrive - nsslgroup.co.uk\Desktop\DAILY NOTES 2025
│
└───1. clientName
    ├───09 September
    │       01.09.2025.docx
    │       02.09.2025.docx
    │       ...
    │       30.09.2025.docx
    └───10 October
            ...
```

Assumptions:
- All files use the `.docx` extension.
- Filenames follow `DD.MM.YYYY.docx` with leading zeros.
- Date ordering is determined solely from the filename date.
- No mixed formats (e.g., PDFs).

## Program Flow

1. User selects a year root folder, client folder, and a month (or the whole year).
2. User specifies a start and end date using the calendar widget or text entry, or drags and drops `.docx` files to bypass selection.
3. The program collects matching files, sorts them chronologically, and merges paragraphs and tables sequentially.
4. During extraction, names from `names.txt` are replaced with `service user`. A final pass normalises variants such as `service user`, `service user's`, and `SU`.
5. User chooses the output location and filename. Suggested format: `DD.MM.YYYY to DD.MM.YYYY.docx`.

### GUI Features

- Date range selector via `tkcalendar.DateEntry`, with text entry fallback.
- Drag-and-drop support via `tkinterdnd2`, with file dialog fallback.
- Progress bar for processing feedback.
- Log window showing processed and skipped files.
- Names management pane backed by `%APPDATA%\DocMergeAnon\names.txt` (Windows) or `~/.config/DocMergeAnon/names.txt` (Linux/macOS).

### Dependencies

Install requirements:

```
pip install python-docx tkcalendar tkinterdnd2
```

### Design Guidelines

- Never modify source documents in place.
- Parse dates strictly from filenames using `DD.MM.YYYY.docx` format.
- Append tables verbatim without altering structure.
- Preserve plural/possessive forms handled by existing regex logic.
- Always prompt for the output path at runtime.
- Fail gracefully when no files match the criteria.
- Keep design extensible for table filtering, page breaks, alternative exports, and multi-client merges.

### Future Ideas

- Multi-threaded reading for large batches.
- Preview merged output before saving.
- Merge multiple clients in one run.
- CLI mode for automation.

### Example Workflow

1. Select `C:\Users\Linco\OneDrive - nsslgroup.co.uk\Desktop\DAILY NOTES 2025`.
2. Choose client folder `1. clientName`.
3. Pick the `09 September` month and set the range `01.09.2025` to `15.09.2025`.
4. Click **Create Merged Document…**.
5. Save as `01.09.2025 to 15.09.2025.docx`.
6. Result: one anonymised Word document containing all notes in that range.
