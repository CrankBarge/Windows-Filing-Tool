# File tool

A small Windows window that renames a file and moves it to the right folder.
You drop a file, type a few words, check the suggestion, and click **File it**.

## Privacy

- It runs only on your PC. The script has no internet command.
- It never overwrites a file. **Undo last** moves the last file back.
- It reads folder and file names under your chosen root. It never reads file contents.
- It saves two files in `%USERPROFILE%\file-tool-data`: `history.csv` and `names-cache.tsv`.
  They contain your real file and folder names. They stay on your PC. Never commit them.

## Requirements

- Windows 10 or 11 with Windows PowerShell 5.1 (already installed).
- No other install.

## Install

1. Download `file-tool.ps1` and `create-shortcut.ps1` into one folder. Example: `C:\Tools\file-tool`.
2. Right-click each file, choose **Properties**, tick **Unblock** if shown, click **OK**.
3. Open PowerShell and run the tool once. Replace the root with the folder you want to file into:

```powershell
powershell -ExecutionPolicy Bypass -File "C:\Tools\file-tool\file-tool.ps1" -Root "C:\Users\YourName\Documents"
```

4. Optional: create a desktop shortcut.

```powershell
powershell -ExecutionPolicy Bypass -File "C:\Tools\file-tool\create-shortcut.ps1" -Root "C:\Users\YourName\Documents"
```

To find your real folder path, open the folder in File Explorer, click the address bar, and copy the text. OneDrive often moves Documents to `C:\Users\YourName\OneDrive\Documents`.

`-Root` is required. Use a folder, not a drive root such as `D:\`. The tool only suggests and files into folders under this root.

## Use

1. Open the tool. Drop one or more files into the window.
2. Type a few words that describe the file.
3. Check the date, the suggested folder and the name. Use the search box to find another folder. Edit the name if needed.
4. Click **File it**. Click **Skip** to leave the file as it is.
5. Click **Undo last** to put the last file back.

The name format is `date_folder_words.ext`. If the target folder already holds named files, the tool copies their style.
The first run reads all file names under the root and builds a cache. Later runs are faster.

## Limits

- The word matching and suggestions are tuned for French and English file names.
- `create-shortcut.ps1` and the tool, downloaded from this repo as a ZIP, worked on that same PC with a normal folder as root. A drive root such as `D:\` is not tested.
- Tested on Windows 11 Home with Windows PowerShell 5.1, on one PC.
- The filing logic was also tested on PowerShell 7.5 on Linux, with invented files.
- Not tested: Windows 10, other PowerShell versions, other display scaling, very long paths, other languages.
- Use a copy of a real file for your first run.
