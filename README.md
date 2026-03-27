# Duplicate File Cleaner

A simple GUI tool to find and remove duplicate files in a specified directory.

## Features
- Scan folder for duplicate files by file type
- Preview duplicate files before deletion
- Selective deletion (choose which files to keep)

## Requirements
- Python 3.7+
- tkinter (usually included with Python)

### Platform Notes
- **Windows**: Works out of the box
- **macOS**: Install tkinter if needed: `brew install python-tk`
- **Linux**: Install tkinter: `sudo apt-get install python3-tk` (Ubuntu/Debian)

## Usage

```bash
python "Duplicate file cleaner.py"
```

Step-by-Step
1. Click Browse folder to select the target directory
2. Select file types to scan (or leave default for all types)
3. Click Refresh list to scan for duplicates
4. Review the duplicate files listed below
5. Select files you want to delete (keep at least one copy)
6. Click Delete Selected to remove duplicates